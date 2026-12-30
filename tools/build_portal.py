"""(주)프레시라인 고객사 재고 조회 페이지 데이터 생성기.

사용법:
    python tools/build_portal.py <GSFM_정기업무 폴더> <설정 파일(json)> <출력 폴더: docs/portal/data>

- 설정 파일(고객사 목록·아이디·비밀번호·엑셀 위치)은 사용자 컴퓨터에만 두고 저장소에 넣지 않는다.
  형식: [{"id": 아이디, "pw": 비밀번호, "name": 화면 이름, "kind": 양식, "start": 시작일, "file": 엑셀 경로, ...}, ...]
- 고객사마다 데이터를 비밀번호로 암호화(AES-GCM, PBKDF2-SHA256)해 <아이디 해시>.json 으로 저장한다.
- 재고 계산은 각 엑셀의 입출고현황 수식과 같은 방식: 기초재고(시작일 기준) + 시작일 이후 입고 − 출고 (+ 조정).
"""
import sys, os, json, base64, hashlib, secrets, math, datetime as dt
from zoneinfo import ZoneInfo
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes

ITER = 310000
LOW_BOX = 5      # 품절 예정: 박스 환산 5박스 미만 (박스로 못 바꾸는 품목은 기본 단위 5 미만)
ROWS_FROM = '2026-10-01'   # 화면의 입출고 상세 내역·배송료 정산은 이 날짜부터만 보낸다(이전 정산분 제외). 재고 계산에는 전체 기간을 쓴다
# 고객사별 조회 시작일 (엑셀 경로 또는 화면 이름에 이 말이 있으면 적용). 설정 파일에 "rows_from" 이 있으면 그 값이 우선
ROWS_FROM_BY_CLIENT = {'두투미': '2026-10-26', '곱창이야기': '2026-10-16'}
TH_WEEKS = 2     # (사용 안 함) 예전 출고 속도 기준
UNIT = {'BOX': '박스', 'PK': '팩', 'EA': '개'}


def rows_from(cfg):
    if cfg.get('rows_from'): return cfg['rows_from']
    where = str(cfg.get('file', '')) + ' ' + str(cfg.get('name', ''))
    return next((v for k, v in ROWS_FROM_BY_CLIENT.items() if k in where), ROWS_FROM)

def id_hash(cid):
    return hashlib.sha256(('freshline-portal:' + cid.strip()).encode('utf-8')).hexdigest()[:24]

def d(v):
    if isinstance(v, dt.datetime): return v.date().isoformat()
    if isinstance(v, dt.date): return v.isoformat()
    return None

def num(v):
    try: return float(v or 0)
    except (TypeError, ValueError): return 0.0

def s(v):
    return str(v).strip() if v is not None and str(v).strip() else ''

def unit_of(v, default):
    return UNIT.get(s(v).upper(), default)


# ---------- 양식별 읽기 ----------
def has_ledger(wb):
    """입고내역·출고내역을 '수불내역' 한 시트(A 일자, B 구분, C 점포명, D 품목명, E 규격, F 수량, G 비고)로 합친 파일인가(2026-12-11 전환)."""
    return '수불내역' in wb.sheetnames

def ledger_rows(wb, unit=None, default='박스'):
    """수불내역 한 시트의 입고·출고·조정 줄. unit 을 주면 모든 줄의 단위를 그것으로(팩 양식), 아니면 규격 칸으로 정한다."""
    rows = []
    for r in wb['수불내역'].iter_rows(min_row=2, max_col=7, values_only=True):
        if not d(r[0]) or not s(r[3]) or s(r[1]) not in ('입고', '출고', '조정'): continue
        rows.append({'일자': d(r[0]), '구분': s(r[1]), '점포': s(r[2]), '품목': s(r[3]), '수량': num(r[5]), '단위': unit or unit_of(r[4], default), '비고': s(r[6])})
    return rows

def load_box_ledger(wb, cfg):
    """표준 양식(박스)인데 입고·출고·조정을 한 시트에 쓰는 것: 입출고현황은 표준과 같고, 수불내역 A 일자, B 구분, C 점포명, D 품목명, E 규격, F 수량(조정은 부족이 음수), G 비고"""
    st = wb['입출고현황']
    items = []
    for r in range(8, st.max_row + 1):
        n = s(st.cell(r, 2).value)
        if not n: break
        if n in ('합계', '소계'): continue
        items.append({'품목': n, '단위': '팩' if n in (cfg.get('pack_items') or []) else cfg.get('unit', '박스'), '입수': None, '기초': num(st.cell(r, cfg['open_col']).value)})
    rows = []
    for r in wb['수불내역'].iter_rows(min_row=2, max_col=7, values_only=True):
        if not d(r[0]) or not s(r[3]) or s(r[1]) not in ('입고', '출고', '조정'): continue
        rows.append({'일자': d(r[0]), '구분': s(r[1]), '점포': s(r[2]), '품목': s(r[3]), '수량': num(r[5]), '단위': unit_of(r[4], cfg.get('unit', '박스')), '비고': s(r[6])})
    return items, rows

def load_standard(wb, cfg):
    """표준 양식: 입출고현황(B 품목, [C 단위], 기초재고 열) / 입고내역 A~E / 출고내역 A 일자, B 브랜드, C 점포, D 품목, E 규격, F 수량, G 비고"""
    st = wb['입출고현황']
    name_col, unit_col, open_col = 2, cfg.get('unit_col'), cfg['open_col']
    items = []
    for r in range(8, st.max_row + 1):
        n = s(st.cell(r, name_col).value)
        if not n: break
        if n in ('합계', '소계'): continue
        u = unit_of(st.cell(r, unit_col).value, None) if unit_col else cfg.get('unit', '박스')
        if unit_col and u is None: continue          # 단위 없는 부자재 등은 제외
        items.append({'품목': n, '단위': u, '입수': None, '기초': num(st.cell(r, open_col).value)})
    if has_ledger(wb): return items, ledger_rows(wb, default=cfg.get('unit', '박스'))
    rows = []
    for r in wb['입고내역'].iter_rows(min_row=2, max_col=5, values_only=True):
        if not d(r[0]) or not s(r[1]): continue
        rows.append({'일자': d(r[0]), '구분': '입고', '점포': '', '품목': s(r[1]), '수량': num(r[3]), '단위': unit_of(r[2], cfg.get('unit', '박스')), '비고': s(r[4]) if len(r) > 4 else ''})
    for r in wb['출고내역'].iter_rows(min_row=2, max_col=7, values_only=True):
        if not d(r[0]) or not s(r[3]): continue
        rows.append({'일자': d(r[0]), '구분': '출고', '점포': s(r[2]), '품목': s(r[3]), '수량': num(r[5]), '단위': unit_of(r[4], cfg.get('unit', '박스')), '비고': s(r[6]) if len(r) > 6 else ''})
    return items, rows

def load_store_first(wb, cfg):
    """표준 양식에서 출고내역에 브랜드 열이 없는 것: A 일자, B 점포, C 품목, D 규격, E 수량, F 비고"""
    items, rows = load_standard(wb, dict(cfg, _skip_out=True))
    rows = [r for r in rows if r['구분'] != '출고']
    for r in wb['출고내역'].iter_rows(min_row=2, max_col=6, values_only=True):
        if not d(r[0]) or not s(r[2]): continue
        rows.append({'일자': d(r[0]), '구분': '출고', '점포': s(r[1]), '품목': s(r[2]), '수량': num(r[4]), '단위': unit_of(r[3], cfg.get('unit', '박스')), '비고': s(r[5]) if len(r) > 5 else ''})
    return items, rows

def pack_items(wb, open_col):
    st, pi = wb['입출고현황'], wb['품목정보']
    per = {}
    for r in range(5, pi.max_row + 1):
        n = s(pi.cell(r, 3).value)
        if n: per[n] = (int(num(pi.cell(r, 7).value)) or None, s(pi.cell(r, 9).value) == '운영 중단')
    items = []
    for r in range(5, st.max_row + 1):          # 위쪽 머리글 줄 수가 바뀌어도 되도록 품목정보에 있는 이름만 읽는다
        n = s(st.cell(r, 2).value)
        if n == '합계': break
        if n not in per: continue
        p, stopped = per[n]
        # 운영 중단 품목은 재고표에는 안 보이지만, 배송료(박스 환산) 계산에는 입수가 필요해서 목록에는 남긴다
        items.append({'품목': n, '단위': '팩', '입수': p, '기초': num(st.cell(r, open_col).value), '중단': stopped})
    return items

def load_pack_info(wb, cfg):
    items = pack_items(wb, 5)
    rows = []
    for r in wb['입고내역'].iter_rows(min_row=2, max_col=5, values_only=True):
        if not d(r[0]) or not s(r[1]): continue
        rows.append({'일자': d(r[0]), '구분': '입고', '점포': '', '품목': s(r[1]), '수량': num(r[3]), '단위': '팩', '비고': s(r[4])})
    for r in wb['출고내역'].iter_rows(min_row=2, max_col=6, values_only=True):
        if not d(r[0]) or not s(r[2]): continue
        rows.append({'일자': d(r[0]), '구분': '출고', '점포': s(r[1]), '품목': s(r[2]), '수량': num(r[4]), '단위': '팩', '비고': s(r[5]),
                     '박스': num(r[3]) if isinstance(r[3], (int, float)) else None})   # 화면에는 출고를 박스로 보여 준다(D열)
    return items, rows

def load_pack_ledger(wb, cfg):
    """입고·출고·조정을 한 시트에 쓰는 양식: 수불내역 A 일자, B 구분, C 점포명, D 품목명, E 규격, F 수량(조정은 부족이 음수), G 비고. 입출고현황 기초재고는 F열"""
    items = pack_items(wb, 6)
    rows = []
    for r in wb['수불내역'].iter_rows(min_row=2, max_col=7, values_only=True):
        if not d(r[0]) or not s(r[3]) or s(r[1]) not in ('입고', '출고', '조정'): continue
        row = {'일자': d(r[0]), '구분': s(r[1]), '점포': s(r[2]), '품목': s(r[3]), '수량': num(r[5]), '단위': '팩', '비고': s(r[6])}
        if row['구분'] == '출고': row['박스'] = num(r[4]) if isinstance(r[4], (int, float)) else None
        rows.append(row)
    return items, rows

def load_brand_pack(wb, cfg):
    st, pi = wb['입출고현황'], wb['품목정보']
    per = {}
    for r in range(6, pi.max_row + 1):
        n = s(pi.cell(r, 4).value)
        if not n or n == '매장명': break
        per[n] = int(num(pi.cell(r, 6).value)) or None
    items = []
    for r in range(8, st.max_row + 1):
        b, n = s(st.cell(r, 2).value), s(st.cell(r, 3).value)
        if b == '합계' or (not b and not n): break
        if not n or n == '소계': continue
        items.append({'품목': n, '브랜드': b, '단위': '팩', '입수': per.get(n), '기초': num(st.cell(r, 6).value)})
    if has_ledger(wb):                                 # 한 시트: 수량은 팩(=입수*박스). 출고 박스 수는 팩 ÷ 입수(낱팩 출고는 0 — 화면에 팩 그대로)
        rows = ledger_rows(wb, unit='팩')
        for r in rows:
            p = per.get(r['품목'])
            if r['구분'] == '출고': r['박스'] = r['수량'] / p if p and abs(r['수량'] % p) < 1e-9 else 0.0
        return items, rows
    rows = []
    for r in wb['입고내역'].iter_rows(min_row=2, max_col=5, values_only=True):
        if not d(r[0]) or not s(r[1]): continue
        rows.append({'일자': d(r[0]), '구분': '입고', '점포': '', '품목': s(r[1]), '수량': num(r[3]), '단위': '팩', '비고': s(r[4])})
    for r in wb['출고내역'].iter_rows(min_row=2, max_col=6, values_only=True):
        if not d(r[0]) or not s(r[2]): continue
        rows.append({'일자': d(r[0]), '구분': '출고', '점포': s(r[1]), '품목': s(r[2]), '수량': num(r[4]), '단위': '팩', '비고': s(r[5]),
                     '박스': num(r[3]) if isinstance(r[3], (int, float)) else None})   # 화면에는 출고를 박스로 보여 준다(D열)
    return items, rows

def load_pack6(wb, cfg):
    st = wb['입출고현황']
    per = {}
    if '품목정보' in wb.sheetnames:                     # 박스입수: 품목정보 E열 ("6팩")
        pi = wb['품목정보']
        for r in range(5, pi.max_row + 1):
            n = s(pi.cell(r, 3).value)
            digits = ''.join(ch for ch in s(pi.cell(r, 5).value) if ch.isdigit())
            if n and digits: per[n] = int(digits)
    items = []
    for r in range(7, st.max_row + 1):
        n = s(st.cell(r, 2).value)
        if not n or n == '합계': break
        items.append({'품목': n, '단위': '팩', '입수': per.get(n, 6), '기초': num(st.cell(r, 8).value)})
    if has_ledger(wb): return items, ledger_rows(wb, unit='팩')
    rows = []
    for r in wb['입고내역'].iter_rows(min_row=2, max_col=5, values_only=True):
        if not d(r[0]) or not s(r[1]): continue
        rows.append({'일자': d(r[0]), '구분': '입고', '점포': '', '품목': s(r[1]), '수량': num(r[3]), '단위': '팩', '비고': s(r[4])})
    for r in wb['출고내역'].iter_rows(min_row=2, max_col=7, values_only=True):
        if not d(r[0]) or not s(r[3]): continue
        rows.append({'일자': d(r[0]), '구분': '출고', '점포': s(r[2]), '품목': s(r[3]), '수량': num(r[5]), '단위': '팩', '비고': s(r[6])})
    return items, rows

def load_single_ledger(wb, cfg):
    st = wb['입출고현황']
    items = []
    for r in range(6, st.max_row + 1):
        n = s(st.cell(r, 3).value)
        if not n: continue
        if n == '합계': break
        p = st.cell(r, 4).value
        items.append({'품목': n, '단위': '개', '입수': int(p) if isinstance(p, (int, float)) and p else None, '기초': num(st.cell(r, 7).value)})
    rows = []
    for r in wb['수불내역'].iter_rows(min_row=2, max_col=6, values_only=True):
        if not d(r[0]) or not s(r[3]) or s(r[1]) not in ('입고', '출고', '조정'): continue
        rows.append({'일자': d(r[0]), '구분': s(r[1]), '점포': '', '품목': s(r[3]), '수량': num(r[4]), '단위': '개', '비고': s(r[5])})
    return items, rows

LOADERS = {'standard': load_standard, 'store_first': load_store_first, 'pack_info': load_pack_info, 'pack_ledger': load_pack_ledger, 'brand_pack': load_brand_pack, 'pack6': load_pack6, 'single_ledger': load_single_ledger, 'box_ledger': load_box_ledger}


# ---------- 계산 ----------
_COPIES = {}    # 엑셀에서 열어 둔 파일의 복사본(한 번 실행하는 동안만 쓴다)

def readable(path):
    """엑셀에서 열어 둔 파일은 바로 읽히지 않는다(Permission denied). 그때는 마지막으로 저장된 내용을 임시 폴더에 복사해 그 복사본을 읽는다."""
    try:
        open(path, 'rb').close(); return path
    except PermissionError:
        if path not in _COPIES:
            import atexit, ctypes, shutil, tempfile
            tmp = tempfile.mkdtemp(prefix='portal_')
            atexit.register(shutil.rmtree, tmp, ignore_errors=True)
            to = os.path.join(tmp, 'copy' + os.path.splitext(path)[1])
            if not ctypes.windll.kernel32.CopyFileW(os.path.abspath(path), to, False): raise
            _COPIES[path] = to
        return _COPIES[path]

def build(cfg, base_dir, with_items=False):
    wb = openpyxl.load_workbook(readable(os.path.join(base_dir, cfg['file'])), data_only=True)
    items, rows = LOADERS[cfg['kind']](wb, cfg)
    nb = cfg.get('no_box')                     # 박스 환산 없이 낱개로만 표시: true(전체) 또는 품목 목록
    if nb:
        for it in items:
            if nb is True or it['품목'] in nb: it['입수'] = None
    start = cfg['start']
    rows.sort(key=lambda x: (x['일자'], {'입고': 0, '조정': 1, '출고': 2}[x['구분']]))
    # 기준일 = 업데이트한 날(한국 시각). 그날 출고가 없어도 재고는 그날 기준이다. 앞날짜로 적힌 줄이 있으면 그 날짜까지
    today = dt.datetime.now(ZoneInfo('Asia/Seoul')).date().isoformat()
    asof = max([today] + [r['일자'] for r in rows])
    end = dt.date.fromisoformat(asof)
    from4 = (end - dt.timedelta(days=13)).isoformat()
    waste = ('폐기', '파손')
    stock = []
    hide = set(cfg.get('hide_items') or [])   # 운영 중단 품목: 재고표에서만 빼고 입출고 내역은 그대로 둔다
    for it in items:
        if it['품목'] in hide or it.get('중단'): continue
        n = it['품목']
        mine = [r for r in rows if r['품목'] == n and r['일자'] >= start]
        q = it['기초'] + sum(r['수량'] for r in mine if r['구분'] == '입고') - sum(r['수량'] for r in mine if r['구분'] == '출고') + sum(r['수량'] for r in mine if r['구분'] == '조정')
        q = round(q, 2)
        wk = sum(r['수량'] for r in mine if r['구분'] == '출고' and from4 <= r['일자'] <= asof and not any(w in r['비고'] for w in waste)) / 2
        weeks = q / wk if wk > 0 else None
        boxes = q if it['단위'] == '박스' else (q // it['입수'] if it['입수'] else None)
        measure = boxes if boxes is not None else q      # 박스로 못 바꾸는 품목은 낱개 수량 그대로
        status = '품절' if q <= 0 else ('품절 예정' if measure < LOW_BOX else '여유')   # 5박스(낱개 품목은 5개) 미만
        stock.append({'품목': n, '브랜드': it.get('브랜드', ''), '수량': q, '단위': it['단위'], '입수': it['입수'], '소진주': weeks, '상태': status})
    if with_items: return asof, stock, rows, items
    return asof, stock, rows


# ---------- 정기 재고조사 ----------
COUNT_SHEETS = ('재고조사내역', '재고조사', '주간재고')    # 고객사마다 시트 이름이 조금씩 다르다

def day_of(v):
    """셀 값을 날짜 문자열로. 날짜 셀이 아니면 '2026-10-29 ...' 처럼 시작하는 글자만 인정한다."""
    if d(v): return d(v)
    t = s(v)[:10]
    try: return dt.date.fromisoformat(t).isoformat()
    except ValueError: return None

def count_put(out, day, name, real):
    if day and name and isinstance(real, (int, float)) and not isinstance(real, bool):
        out.setdefault(day, {'메모': '', '품목': {}})['품목'][name] = real

def counts_by_row(ws, hr, date_col, out):
    """조사일이 세로로 쌓이는 양식: hr 줄에 품목 이름(한 품목당 전산·실사·차이 3칸), 날짜 줄마다 실사재고"""
    head = {s(ws.cell(hr, c).value): c for c in range(1, ws.max_column + 1) if s(ws.cell(hr, c).value)}
    memo_col = head.get('비고')
    names = {n: c for n, c in head.items() if c > date_col and n != '비고'}
    for r in range(hr + 2, ws.max_row + 1):
        day = day_of(ws.cell(r, date_col).value)
        if not day: continue
        for n, c in names.items(): count_put(out, day, n, ws.cell(r, c + 1).value)
        if memo_col and day in out: out[day]['메모'] = s(ws.cell(r, memo_col).value)

def counts_by_col(ws, hr, name_col, out):
    """조사일이 가로로 늘어서는 양식: hr 줄에 날짜(날짜당 전산·실사·차이 3칸), 줄마다 품목, 맨 아래 비고 줄"""
    days = {c: day_of(ws.cell(hr, c).value) for c in range(name_col + 1, ws.max_column + 1)}
    days = {c: v for c, v in days.items() if v}
    for r in range(hr + 2, ws.max_row + 1):
        n = s(ws.cell(r, name_col).value)
        for c, day in days.items():
            count_put(out, day, n, ws.cell(r, c + 1).value)
        if not n and s(ws.cell(r, 2).value) == '비고':
            for c, day in days.items():
                if day in out: out[day]['메모'] = s(ws.cell(r, c).value)

def counts_weekly(ws, out):
    """주간재고 양식(두투미): ① 전산재고 / ② 실사재고 / ③ 차이 표가 위아래로 있고 ② 표만 읽는다"""
    top = next(r for r in range(1, ws.max_row + 1) if s(ws.cell(r, 2).value).startswith('②'))
    hr = top + 1
    days = {c: day_of(ws.cell(hr, c).value) for c in range(5, ws.max_column + 1)}
    days = {c: v for c, v in days.items() if v}
    for r in range(hr + 1, ws.max_row + 1):
        if s(ws.cell(r, 2).value).startswith('③'): break
        n = s(ws.cell(r, 3).value)
        for c, day in days.items(): count_put(out, day, n, ws.cell(r, c).value)

def read_counts(wb):
    """재고조사 시트에서 실사재고를 입력한 값만 {일자: {'메모', '품목': {이름: 실사}}} 로 읽는다. 시트가 없으면 빈 값."""
    name = next((n for n in COUNT_SHEETS if n in wb.sheetnames), None)
    if not name: return {}
    ws, out = wb[name], {}
    if name == '주간재고':
        counts_weekly(ws, out); return out
    for r in range(1, min(ws.max_row, 10) + 1):
        vals = {c: ws.cell(r, c).value for c in range(1, ws.max_column + 1)}
        date_col = next((c for c, v in vals.items() if s(v).startswith('조사일')), None)
        if date_col:
            counts_by_row(ws, r, date_col, out); return out
        if any(day_of(v) for v in vals.values()):
            name_col = next(c for c, v in vals.items() if s(v) == '품목명')
            counts_by_col(ws, r, name_col, out); return out
    return out

def stock_counts(cfg, stock, rows, items, base_dir):
    """재고조사 시트에서 실사재고를 입력한 회차만 읽어, 그날 끝 대시보드 재고와 비교한다. 운영 중단 품목은 뺀다. 조회 시작일 이전 회차와 설정 count_hide 의 회차도 뺀다. 최신 회차가 앞."""
    try:
        rounds = read_counts(openpyxl.load_workbook(readable(os.path.join(base_dir, cfg['file'])), data_only=True))
    except Exception as e:
        print(cfg['name'], '재고조사 시트를 못 읽어 생략:', e); return []
    op = {it['품목']: it['기초'] for it in items}
    sign = {'입고': 1, '출고': -1, '조정': 1}
    out = []
    for day, c in rounds.items():
        if day < rows_from(cfg) or day in cfg.get('count_hide', []): continue   # 설정 "count_hide": 아직 고객사에 보이지 않을 재고조사 회차(일자)
        lines = []
        for st in stock:
            real = c['품목'].get(st['품목'])
            if real is None: continue
            mine = [x for x in rows if x['품목'] == st['품목'] and cfg['start'] <= x['일자'] <= day]
            book = round(op.get(st['품목'], 0) + sum(sign[x['구분']] * x['수량'] for x in mine), 2)
            lines.append({'품목': st['품목'], '전산': book, '실사': real})
        if lines:
            out.append({'일자': day, '메모': c['메모'], '품목': lines})
    return sorted(out, key=lambda x: x['일자'], reverse=True)


# ---------- 배송료 ----------
FEE_SKIP = '배송료 제외'                          # 비고에 이 문구가 있을 때만 배송료에서 제외(띄어쓰기 무시). 없으면 청구
def fee_period(cycle, asof):
    d = dt.date.fromisoformat(asof)
    if cycle == 'half':                         # 1~15일, 16일~말일
        last = (d.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
        return (d.replace(day=1), d.replace(day=15)) if d.day <= 15 else (d.replace(day=16), last)
    if cycle == 'week':                         # 월~토
        mon = d - dt.timedelta(days=d.weekday())
        return mon, mon + dt.timedelta(days=5)
    last = (d.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
    return d.replace(day=1), last

def fee_lines_sheet(f, base_dir):
    """배송현황 파일(합포장 등을 반영해 따로 관리하는 파일)에서 배송료 줄 만들기.
    box_list: '전체' 시트 B 일자, C 거래처, D 출고수량 → 수량 × 단가
    line_amount: '전체' 시트 B 출고유형, C 일자, D 거래처, E 품목, F 박스, J 총 합계금액, L 미청구 사유(있으면 합계 제외)"""
    src = f['source']
    wb = openpyxl.load_workbook(readable(os.path.join(base_dir, src['file'])), data_only=True, read_only=True)
    ws = wb['전체']
    out = []
    if src['kind'] == 'box_list':
        for r in ws.iter_rows(min_row=2, max_col=5, values_only=True):
            if not isinstance(r[1], dt.datetime) or not isinstance(r[3], (int, float)): continue
            x = '모회사 출고' if '금산' in str(r[2] or '') else ''
            out.append({'d': r[1].date().isoformat(), 's': str(r[2] or ''), 'i': '', 'q': r[3], 'a': 0 if x else r[3] * f['price'], 'x': x})
    else:
        for r in ws.iter_rows(min_row=2, max_col=12, values_only=True):
            if not isinstance(r[2], dt.datetime) or not isinstance(r[9], (int, float)) or is_truck(r[1], r[3]): continue   # 용차 줄은 fee_extra_sheet 가 따로 읽는다
            x = '특판' if '특판' in str(r[1] or '') and not src.get('include_special') else ''
            note = str(r[11] or '').strip() if len(r) > 11 else ''   # L열 = 배송료 미청구 사유(파손 재출고 등, 출고앱 noFee.ts → excel-fill 이 H=0 과 함께 적음)
            if note and not x: x = note
            out.append({'d': r[2].date().isoformat(), 's': str(r[3] or ''), 'i': str(r[4] or ''), 'q': r[5] or 0, 'a': 0 if x else r[9], 'x': x})
    wb.close()
    return out

FEE_TYPES = ('효자동', '오리덕애', '삼계9900', 'CJ특판')
TRUCK_ROWS_FROM = '2026-12-14'                    # 이 날부터 용차는 배송현황 '전체' 시트의 한 줄로 적는다(예전 '■ 별도 청구 건' 칸은 읽지 않는다)
def is_truck(kind, store):
    """배송현황 '전체' 시트의 용차 줄: 출고유형에 '용차'가 있거나, 거래처명과 같은 이름(예: 고삼농협 | 고삼농협)을 적은 줄. 박스 수 × 단가가 아니라 배송비 칸 금액 그대로 청구한다."""
    kind, store = s(kind), s(store)
    return '용차' in kind or (bool(kind) and kind == store and kind not in FEE_TYPES)

def fee_extra_sheet(f, base_dir):
    """배송현황 '전체' 시트의 용차 줄 → 별도 청구 줄들. 금액 = H 배송비(부가세 포함). 건별 목록이 없는 양식(box_list)이면 None."""
    src = f['source']
    if src['kind'] == 'box_list': return None
    wb = openpyxl.load_workbook(readable(os.path.join(base_dir, src['file'])), data_only=True, read_only=True)
    out = []
    for r in wb['전체'].iter_rows(min_row=2, max_col=12, values_only=True):
        if not isinstance(r[2], dt.datetime) or not is_truck(r[1], r[3]) or not isinstance(r[7], (int, float)) or not r[7]: continue
        out.append({'d': r[2].date().isoformat(), 'k': '용차 비용', 's': s(r[3]).replace('용차', '').strip() or s(r[3]), 'a': round(r[7])})
        if r[9] != r[7]: print(f"[참고] 용차 줄 금액 확인: {out[-1]['d']} {out[-1]['s']} 배송비 {r[7]:,} / 총 합계금액 {r[9]} (대시보드에는 배송비 칸 금액을 씀)")
    wb.close()
    return out

def fee_lines_ledger(f, items, rows):
    per = {it['품목']: it['입수'] for it in items}
    out = []
    for r in rows:
        if r['구분'] != '출고': continue
        memo, store = r['비고'] or '', r['점포'] or ''
        fixed = '모회사 출고' if '금산' in store else ('재고 조정' if '조정' in store.replace(' ', '') else None)
        why = fixed or (FEE_SKIP if FEE_SKIP.replace(' ', '') in memo.replace(' ', '') else None)
        if why and any(x.get('일자') == r['일자'] and x.get('품목') == r['품목'] for x in f.get('force_include', [])): why = None   # 사용자가 넣으라고 한 건
        if not why:                                                                                                        # 사용자가 빼라고 한 건(재고 조정 등)
            ex = next((x for x in f.get('force_exclude', []) if x.get('일자') == r['일자'] and x.get('품목') == r['품목'] and (not x.get('점포') or x['점포'] == store)), None)
            if ex: fixed = why = ex.get('사유') or '재고 조정'
        if why:
            out.append({'d': r['일자'], 's': store, 'i': r['품목'], 'q': r['수량'], 'u': r['단위'], 'a': 0, 'x': why if fixed else memo}); continue
        if f.get('unit', '박스') == '박스':
            if r['단위'] == '박스': n = r['수량']
            elif per.get(r['품목']): n = r['수량'] / per[r['품목']]
            else:                                   # 박스로 못 바꾸는 품목은 배송료 계산 안 함
                if r['일자'] >= '2026-12-23' and r['단위'] == '팩': print(f"[참고] 배송료 계산 못 함(박스입수 없음): {r['일자']} {store} {r['품목']} {r['수량']:g}팩")
                continue
            n = math.ceil(n - 1e-9)                # 0.6박스처럼 나누어떨어지지 않는 출고도 1박스로 계산
        else:
            n = r['수량']                       # 팩 단위 요금(열문집)
        out.append({'d': r['일자'], 's': store, 'i': r['품목'], 'q': n, 'a': n * f['price'], 'x': ''})
    return out

def fee_summary(cfg, items, rows, asof, base_dir=''):
    """배송료: 전체 기간의 줄을 담아 보내고(화면에서 기간별 조회), 현재 정산 기간 합계도 함께 계산."""
    f = cfg.get('fee')
    if not f: return None
    if f.get('source'):
        try: lines = fee_lines_sheet(f, base_dir)
        except Exception as e:
            print(cfg['id'], '배송현황 파일을 못 읽어 지난번 정산을 그대로 둠:', e); return None
    else:
        lines = fee_lines_ledger(f, items, rows)
    rf = rows_from(cfg)
    lines = sorted((x for x in lines if x['d'] >= rf), key=lambda x: x['d'])   # 조회 시작일 이전 출고는 정산에서 뺀다
    a, b = fee_period(f.get('cycle', 'month'), asof)
    a = max(a, dt.date.fromisoformat(rf))
    cur = [x for x in lines if a.isoformat() <= x['d'] <= b.isoformat()]
    unit = f.get('unit', '박스') if not f.get('source') else '박스'
    extra = None
    if f.get('source'):
        try: extra = fee_extra_sheet(f, base_dir)
        except Exception as e: print(cfg['id'], '용차 줄을 못 읽음:', e)
    if extra is not None:
        return {'cycle': f.get('cycle', 'month'), 'price': f['price'], 'unit': unit, 'from': a.isoformat(), 'to': b.isoformat(),
                'qty': round(sum(x['q'] for x in cur if not x['x']), 2), 'total': round(sum(x['a'] for x in cur)),
                'unknown': [], 'lines': lines, 'extra': extra}
    return {'cycle': f.get('cycle', 'month'), 'price': f['price'], 'unit': unit, 'from': a.isoformat(), 'to': b.isoformat(),
            'qty': round(sum(x['q'] for x in cur if not x['x']), 2), 'total': round(sum(x['a'] for x in cur)),
            'unknown': [], 'lines': lines}

def fee_vat(cfg, fee):
    """설정 fee 에 "vat_included": true 가 있으면 화면에 '부가세 포함'이라고 적는다."""
    if fee and cfg.get('fee', {}).get('vat_included'): fee['vat'] = True
    return fee

def show_row(r, per=None):
    """화면용 줄: 출고를 박스로 기록한 양식은 출고 수량을 박스로 바꿔 보여 준다(재고 계산은 팩 그대로).
    박스가 0이거나 팩 수량이 박스 × 입수와 맞지 않으면(낱팩 출고) 팩 수량 그대로 보여 준다.
    엑셀 다운로드용으로 엑셀에 적힌 박스 수량('박스수량')은 항상 함께 보낸다."""
    r = dict(r); box = r.pop('박스', None)
    if r['구분'] == '출고' and box is not None:
        r['박스수량'] = box
        n = (per or {}).get(r['품목'])
        if box and (not n or abs(box * n - r['수량']) < 1e-9):
            r['재고수량'] = r['수량']               # 지난 날짜 재고를 되돌려 계산할 때는 팩 수량이 필요하다
            r['수량'], r['단위'] = box, '박스'
    return r

def encrypt(payload, password, cid=''):
    # salt 는 고객사마다 고정: 데이터가 매일 바뀌어도 같은 키가 나와서, 브라우저 탭에 로그인 상태를 유지할 수 있다
    salt = hashlib.sha256(('freshline-salt:' + cid.strip()).encode('utf-8')).digest()[:16] if cid else secrets.token_bytes(16)
    iv = secrets.token_bytes(12)
    key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(password.encode('utf-8'))
    ct = AESGCM(key).encrypt(iv, json.dumps(payload, ensure_ascii=False).encode('utf-8'), None)
    b = lambda x: base64.b64encode(x).decode()
    return {'v': 2, 'iter': ITER, 'salt': b(salt), 'iv': b(iv), 'ct': b(ct)}

def main(base_dir, cfg_file, out_dir, only=None):
    clients = json.load(open(cfg_file, encoding='utf-8'))
    pws = {c['id']: c.get('pw') for c in clients if c.get('pw')}
    checked = dt.datetime.now(ZoneInfo('Asia/Seoul')).strftime('%Y-%m-%d %H:%M')
    os.makedirs(out_dir, exist_ok=True)
    results = []
    built = {}
    for cfg in clients:
        if cfg.get('kind') == 'admin' or cfg.get('portal') is False: continue
        if only and cfg['id'] not in only: continue
        if cfg['id'] not in pws:
            results.append((cfg['id'], '비밀번호 없음 - 건너뜀')); continue
        try:
            asof, stock, rows, items = build(cfg, base_dir, with_items=True)
        except Exception as e:  # 한 고객사 파일이 깨져도 나머지는 계속
            results.append((cfg['id'], f'실패: {e}')); continue
        payload = {'name': cfg['name'], 'asof': asof, 'checked': checked, 'low': LOW_BOX, 'stock': stock, 'from': rows_from(cfg), 'rows': [show_row(r, {it['품목']: it['입수'] for it in items}) for r in rows if r['일자'] >= rows_from(cfg)], 'fee': fee_vat(cfg, fee_summary(cfg, items, rows, asof, base_dir))}
        keep_extra(payload, os.path.join(out_dir, id_hash(cfg['id']) + '.json'), pws[cfg['id']], bool(cfg.get('fee')))
        if not cfg.get('stock_only'):
            payload['count'] = stock_counts(cfg, stock, rows, items, base_dir)
        if cfg.get('stock_only'):               # 재고만 보는 계정(예: 가맹점주): 입출고 내역·배송료는 암호화 데이터에도 넣지 않는다
            payload.update(rows=[], fee=None, stock_only=True)
        json.dump(encrypt(payload, pws[cfg['id']], cfg['id']), open(os.path.join(out_dir, id_hash(cfg['id']) + '.json'), 'w'))
        built[cfg['id']] = payload
        results.append((cfg['id'], asof, [(x['품목'], x['수량'], x['단위'], x['상태']) for x in stock], payload['fee'] and {k: payload['fee'][k] for k in ('from', 'to', 'qty', 'total', 'unknown')}))
    if built:                                   # 관리자 화면 데이터: 고객사 데이터가 하나라도 바뀌면 함께 다시 만든다
        admins = [c for c in clients if c.get('kind') == 'admin' and c.get('pw')]
        extra = order_data(clients, base_dir, admins[0]) if admins else None
        for adm in admins:
            try:
                build_admin(adm, clients, pws, built, out_dir, checked, extra)
                results.append((adm['id'], '관리자 화면 갱신'))
            except Exception as e:
                results.append((adm['id'], f'관리자 화면 실패: {e}'))
    for r in results: print(r)
    return results

def keep_extra(payload, path, password, had_fee=False):
    """별도 청구(용차): TRUCK_ROWS_FROM 전의 용차는 배송현황 엑셀에 줄이 없고 예전에 올린 데이터에만 있으므로 그대로 이어 붙인다(그날 줄을 엑셀에 새로 적었으면 엑셀 것만)."""
    fee = payload.get('fee')
    if had_fee and not fee:                     # 배송현황 파일을 못 읽었으면 정산 칸을 비우지 말고 지난번 정산을 그대로 둔다
        try: payload['fee'] = decrypt_file(path, password).get('fee')
        except Exception: pass
        return
    if not fee or 'extra' not in fee: return
    old = []
    try: old = (decrypt_file(path, password).get('fee') or {}).get('extra') or []
    except Exception: pass
    now = {x['d'] for x in fee['extra']}
    old = [x for x in old if x.get('d', '') < TRUCK_ROWS_FROM and x['d'] not in now and x.get('a')]
    fee['extra'] = sorted(old + fee['extra'], key=lambda x: x['d'])

def decrypt_file(path, password):
    blob = json.load(open(path))
    b = base64.b64decode
    key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=b(blob['salt']), iterations=blob['iter']).derive(password.encode('utf-8'))
    return json.loads(AESGCM(key).decrypt(b(blob['iv']), b(blob['ct']), None))

# ---------- 관리자 화면: 발주내역 · 실출고내역 ----------
# 관리자 표의 엑셀 두 가지에 쓸 데이터(관리자 파일에만 담는다. 고객사 파일에는 넣지 않는다).
# - 발주: 두투미·곱창이야기는 FL RELEASE(위탁 출고 박스 앱)에 등록된 발주 줄, 그 밖은 발주 누적 테이블(없으면 구글 시트 'GSFM_출고내역통합_자동화'를 내려받은 파일)
# - 실출고 엑셀은 화면이 고객사 배송료 정산 줄(fee.lines)과 별도 청구(fee.extra)로 만든다(금액 포함, 합계 제외 출고는 뺀다). 'shipped'(FL RELEASE 작업자 입력 박스)는 데이터에만 남아 있다
# 관리자 설정에 "orders_source"(xlsx 경로)·"release"({"url", "env"})를 적으면 그 값이 우선.
ORDERS_SRC = 'C:/dev/gsfm-run/ledger/source.xlsx'
ORDERS_TABLE = 'Claude outputs/4_자동화_작업파일/발주누적.json'   # 발주 누적 테이블(GSFM_정기업무 폴더 기준). 있으면 통합 구글 시트 대신 이것을 쓴다

def orders_table_path(base_dir, adm=None):
    p = (adm or {}).get('orders_table') or os.path.join(base_dir, ORDERS_TABLE)
    return p if os.path.exists(p) else None
RELEASE = {'url': 'https://fl-release.vercel.app', 'env': 'C:/dev/FL_RELEASE/.env.import.local'}
RELEASE_CLIENTS = ('두투미', '곱창이야기')    # FL RELEASE 의 고객사 이름(엑셀 경로나 화면 이름에 이 말이 있으면 그 고객사)
KST = ZoneInfo('Asia/Seoul')

def release_name(cfg):
    where = str(cfg.get('file', '')) + ' ' + str(cfg.get('name', ''))
    return next((n for n in RELEASE_CLIENTS if n in where), None)

def sheet_orders(src_file, clients, base_dir):
    """구글 시트 통합 출고내역에서 고객사별 발주 줄을 고른다(수불 자동 입력과 같은 판정. 보류·추정 줄도 발주이므로 모두 담는다)."""
    import ledger_sync as ls
    targets = [c for c in clients if c.get('sync') and c.get('kind') != 'admin' and c.get('portal') is not False]
    if not targets: return {}
    first = dt.date.fromisoformat(min(rows_from(c) for c in targets))
    src = [r for r in ls.load_source(src_file) if r[0] >= first]
    zone = {(r[0],) + tuple(r[2:7]): s(r[1]) for r in src}
    made, cfg_of = [], {}
    for cfg in targets:
        try:
            items, per, ledger, _ = ls.read_client(cfg, os.path.join(base_dir, cfg['file']))
        except Exception as e:
            print(cfg['name'], '발주내역 생략(수불 엑셀을 못 읽음):', e); continue
        sy, L = cfg['sync'], ls.LAYOUT[cfg['kind']]
        made.append(ls.Client(cfg['id'], sy.get('brands', []), sy.get('tags', []), items, sorted({x['점포'] for x in ledger if x['점포']}),
                              L['base'], per, sy.get('aliases'), sy.get('pk_as_box', False), sy.get('exclude'), cfg.get('pack_items')))
        cfg_of[cfg['id']] = cfg
    out = {cid: [] for cid in cfg_of}
    for m in ls.classify(src, made):
        day = m['일자'].isoformat()
        if day < rows_from(cfg_of[m['고객사']]): continue
        out[m['고객사']].append({'d': day, 'z': zone.get((m['일자'], m['원본브랜드'], m['원본점포'], m['원본품목'], m['원본단위'], m['원본수량']), ''),
                               'b': s(m['원본브랜드']), 's': s(m['원본점포']), 'i': s(m['원본품목']), 'u': s(m['원본단위']), 'q': m['원본수량'], 'm': m['품목']})
    for v in out.values(): v.sort(key=lambda x: (x['d'], x['s'], x['i']))
    return out

def release_fetch(conf):
    """FL RELEASE 전체 출고 기록(/api/export?table=shipments). 열쇠는 이 PC 의 .env.import.local(IMPORT_TOKEN)에서 읽고 어디에도 남기지 않는다."""
    import urllib.request
    if conf['url'] in _SHIPS: return _SHIPS[conf['url']]
    token = next(l.split('=', 1)[1].strip() for l in open(conf['env'], encoding='utf-8-sig') if l.startswith('IMPORT_TOKEN='))
    # 한 번에 다 받으면 Vercel 응답 한도(4.5MB)에 걸리므로 next 가 null 일 때까지 나눠 받는다. 하나라도 실패하면 오류(일부만 쓰지 않는다)
    ships, after = [], 0
    while after is not None:
        req = urllib.request.Request(f"{conf['url'].rstrip('/')}/api/export?table=shipments&after={after}", headers={'Authorization': 'Bearer ' + token})
        with urllib.request.urlopen(req, timeout=60) as r:
            page = json.load(r)
        if page['table'] != 'shipments' or (page['next'] is not None and page['next'] <= after): raise RuntimeError('출고앱 응답 모양이 다름')
        ships += page['rows']; after = page['next']
    _SHIPS[conf['url']] = ships
    return ships

_SHIPS = {}     # 한 번 실행하는 동안 받은 출고 기록(발주내역·발주 누적 출고여부가 같이 쓴다)

def release_rows(shipments, name, first):
    """한 고객사의 FL RELEASE 기록 → (발주 줄, 실출고 줄). 실출고는 박스 칸마다 한 줄, 작업자가 아직 입력하지 않은 매장은 '미입력' 한 줄."""
    num_text = lambda n: f'{n:g}' if isinstance(n, (int, float)) else s(n)
    orders, shipped = [], []
    for sh in sorted((x for x in shipments if x.get('client') == name and s(x.get('ship_date')) >= first), key=lambda x: (x['ship_date'], x['store_name'], x['id'])):
        day, store, lines = sh['ship_date'][:10], s(sh.get('store_name')), sh.get('lines') or []
        unit = {s(l.get('item')): s(l.get('unit')) for l in lines}
        for l in lines:
            orders.append({'d': day, 's': store, 'i': s(l.get('item')), 'q': l.get('quantity') or 0, 'u': s(l.get('unit')), 'n': s(l.get('note')), 'by': s(sh.get('created_by'))})
        memo, by, at = s(sh.get('memo')), s(sh.get('completed_by')), ''
        if sh.get('completed_at'):
            at = dt.datetime.fromisoformat(str(sh['completed_at']).replace('Z', '+00:00')).astimezone(KST).strftime('%Y-%m-%d %H:%M')
        boxes = sh.get('boxes')
        if not at or boxes is None:
            shipped.append({'d': day, 's': store, 'x': '미입력', 'memo': memo}); continue
        if not boxes:
            shipped.append({'d': day, 's': store, 'x': '박스 없음', 'at': at, 'by': by, 'memo': memo}); continue
        for b in boxes:
            its = [s(i) for i in b.get('items') or []]
            qty = b.get('qty') or {}
            shipped.append({'d': day, 's': store, 'i': ' / '.join(its), 'q': b.get('count') or 0,
                            'p': '합포장' if b.get('packed') or len(its) > 1 else '',
                            'c': ', '.join(f'{i} {num_text(qty[i])}{unit.get(i, "")}' for i in its if i in qty),
                            'at': at, 'by': by, 'memo': memo})
    return orders, shipped

def order_data(clients, base_dir, adm):
    """고객사 아이디별 {'orders': 발주 줄, 'orders_src', ['shipped': 실출고 줄]} 과 데이터 기준 시각. 못 읽은 쪽은 빠지고(이전 관리자 파일 값을 그대로 쓴다) 이유를 출력한다."""
    out, at = {}, {}
    src = adm.get('orders_source') or orders_table_path(base_dir, adm) or ORDERS_SRC
    try:
        for cid, rows in sheet_orders(src, clients, base_dir).items():
            out[cid] = {'orders': rows, 'orders_src': 'sheet'}
        at['sheet'] = dt.datetime.fromtimestamp(os.path.getmtime(src), KST).strftime('%Y-%m-%d %H:%M')
    except Exception as e:
        print('구글 시트 발주내역 생략(이전 데이터 유지):', e)
    try:
        ships = release_fetch(dict(RELEASE, **(adm.get('release') or {})))
        for c in clients:
            name = release_name(c)
            if not name or c.get('kind') == 'admin' or c.get('stock_only') or c.get('portal') is False: continue
            orders, shipped = release_rows(ships, name, rows_from(c))
            out[c['id']] = {'orders': orders, 'orders_src': 'release', 'shipped': shipped}
        at['release'] = dt.datetime.now(KST).strftime('%Y-%m-%d %H:%M')
    except Exception as e:
        print('FL RELEASE 발주·실출고 내역 생략(이전 데이터 유지):', e)
    return out, at

ORDER_KEYS = ('orders', 'orders_src', 'shipped')
ADMIN_ONLY_KEYS = ('account', 'name', 'from', 'fee', 'stock_only') + ORDER_KEYS

def build_admin(adm, clients, pws, built, out_dir, checked, extra=None):
    """관리자 계정: 모든 고객사 데이터를 한 파일에 담는다(이번에 안 만든 고객사는 기존 파일을 풀어서 쓴다). 시험용 계정(test)은 뺀다."""
    extra, extra_at = extra or ({}, {})
    old, old_at = {}, {}
    try:                                        # 이번에 못 읽은 발주·실출고 데이터는 지난번 관리자 파일 것을 그대로 둔다
        prev = decrypt_file(os.path.join(out_dir, id_hash(adm['id']) + '.json'), adm['pw'])
        old, old_at = {c.get('account'): c for c in prev.get('clients', [])}, prev.get('orders_at') or {}
    except Exception: pass
    out = []
    for c in clients:
        if c.get('kind') == 'admin' or c.get('test') or c.get('portal') is False or c['id'] not in pws: continue
        pl = built.get(c['id'])
        path = os.path.join(out_dir, id_hash(c['id']) + '.json')
        if pl is None and os.path.exists(path):
            try: pl = decrypt_file(path, pws[c['id']])
            except Exception: pl = None
        if pl is None: continue
        pl = dict(pl, account=c['id'], file=c.get('file'))
        if c.get('stock_only'): pl['name'] = c.get('admin_name') or pl['name'] + ' (가맹점용)'   # 재고만 보는 계정(점주용)은 이름을 구분해 본 계정 바로 아래에
        else: pl.update(extra.get(c['id']) or {k: old[c['id']][k] for k in ORDER_KEYS if k in old.get(c['id'], {})})
        out.append(pl)
    main_of = {x['file']: i for i, x in enumerate(out) if not x.get('stock_only')}
    out = sorted(out, key=lambda x: (main_of.get(x['file'], len(out)) if x.get('stock_only') else out.index(x), bool(x.get('stock_only'))))
    for x in out: x.pop('file', None)
    if adm.get('no_client_view'):               # 고객사 화면에 들어가지 못하는 관리자(예: 관리팀): 관리자 표·엑셀에 쓰는 값만 남긴다(재고·입출고 내역은 데이터에도 넣지 않음)
        out = [{k: x[k] for k in ADMIN_ONLY_KEYS if k in x} for x in out]
    payload = {'admin': True, 'name': adm.get('name', '관리자'), 'checked': checked, 'low': LOW_BOX,
               'schedule': adm.get('schedule', []), 'orders_at': dict(old_at, **extra_at), 'clients': out}
    if adm.get('no_client_view'): payload['no_client_view'] = True
    json.dump(encrypt(payload, adm['pw'], adm['id']), open(os.path.join(out_dir, id_hash(adm['id']) + '.json'), 'w'))

if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4:] or None)
