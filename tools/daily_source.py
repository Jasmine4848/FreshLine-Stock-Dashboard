"""날짜별 발주 파일(GSFM_발주정리시트_YYMMDD) → 통합 출고내역과 같은 모양의 행.

통합 구글 시트(GSFM_출고내역통합_자동화)의 앱스 스크립트(runImport)와 같은 규칙으로 만든다.
- 읽는 시트: 직배송(냉장) · 오전배송1차(냉장냉동) · 배송대행 · 지방용차출고건  (미출고 건·CS전달내역 등은 읽지 않는다)
  * 직배송(냉장)은 스크립트와 같이 토요일 파일에서만 읽는다(사용자 결정 2026-12-01).
  * 스크립트는 머리글에 '매장명'이 없는 시트를 건너뛴다(요즘 지방용차출고건). 여기서는 품목 왼쪽 칸을 점포명으로 보고 읽는다.
- 권역: 직배송·오전배송1차 = 수도권 / 배송대행·지방용차출고건 = 지방권
- 브랜드: 스크립트 getBrand 와 같다. 점포명에 특정 말이 들어 있으면 그 브랜드, 아니면 점포명의 첫 단어, 없으면 '기타'
- 출고일자: 파일 이름의 YYMMDD. 지방용차출고건만 (1) 요청사항 칸에 적힌 날짜 (2) 시트 위쪽 날짜 칸 (3) 파일 이름 순서
- 점포명·품목·수량이 있는 줄만 (수량은 0보다 큰 숫자)

사용법:
    python tools/daily_source.py <날짜별 xlsx> [<날짜별 xlsx> ...]        → 읽은 행 수를 시트별로 출력
"""
import sys, os, re, datetime as dt
import openpyxl

SHEETS = (('오전배송1차(냉장냉동)', '수도권'), ('배송대행', '지방권'), ('지방용차출고건', '지방권'), ('직배송(냉장)', '수도권'))


def _key(name):
    return re.sub(r'\s', '', str(name or ''))


# 스크립트 getBrand: 점포명에 왼쪽 말이 들어 있으면 오른쪽 브랜드(위에서부터 먼저 맞는 것)
BRAND_RULES = (('뽁식당', '뽁식당'), ('카사데타코', '카사데타코'), ('오복당', '오복당'), ('강호랭이', '강호랭이분식'), ('탄천', '탄천갈매기'),
               ('소촌갈비', '소촌갈비찜'), ('소향몽', '소향몽'), ('잇라이트', '잇라이트'), ('올데이파스타', '올데이파스타'),
               ('이타다키밥스', '이타다키밥스'), ('삐삣버거', '삐삣버거'), ('오찬숯불고기', '오찬숯불고기'))
SAT_ONLY = '직배송(냉장)'               # 토요일 파일에서만 읽는 시트
DATE_OVERRIDE = ('지방용차출고건',)     # 요청사항·시트 위쪽 날짜로 출고일자를 정하는 시트


def brand_of(store):
    s = str(store or '')
    for word, brand in BRAND_RULES:
        if word in s: return brand
    parts = s.split()
    return parts[0] if parts else '기타'


def _ymd(y, m, d):
    try: return dt.date(y, m, d)
    except ValueError: return None


def text_date(text, base):
    """요청사항 글에서 날짜를 뽑는다(스크립트 extractDateFromText). 예: '8/26(수) 출고' → 기준일과 가장 가까운 해의 8월 26일"""
    s = str(text or '').strip()
    if not s: return None
    m = re.search(r'(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})', s)
    if m: return _ymd(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.search(r'(\d{1,2})\s*[.\-/월]\s*(\d{1,2})', s)
    if not m or not base: return None
    cands = [c for c in (_ymd(y, int(m.group(1)), int(m.group(2))) for y in (base.year - 1, base.year, base.year + 1)) if c]
    return min(cands, key=lambda c: abs((c - base).days)) if cands else None


def _num(q):
    if isinstance(q, bool): return None
    if isinstance(q, (int, float)): return float(q)
    try: return float(str(q).replace(',', '').strip())
    except ValueError: return None


def file_date(path):
    m = re.search(r'(\d{2})(\d{2})(\d{2})(?!\d)', os.path.basename(path))
    if not m: return None
    try: return dt.date(2000 + int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError: return None


def read_daily(path):
    """[(출고일자 date, 권역, 브랜드, 점포명, 품목, 규격, 수량, 시트이름)] 을 돌려준다. 스크립트처럼 오전배송1차 → 배송대행 → 지방용차출고건 → 직배송 순서."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    by_key = {_key(n): n for n in wb.sheetnames}
    fallback = file_date(path)
    out = []
    for want, region in SHEETS:
        name = by_key.get(_key(want))
        if not name: continue
        if want == SAT_ONLY and not (fallback and fallback.weekday() == 5): continue     # 직배송(냉장)은 토요일 파일만
        day, cols = None, None
        for r in wb[name].iter_rows(values_only=True):
            r = list(r[:20])
            if day is None and cols is None:
                d = next((c for c in r if isinstance(c, dt.datetime)), None)
                if d: day = d.date()
            txt = [str(c).strip() if isinstance(c, str) else None for c in r]
            if '품목' in txt and '수량' in txt:                 # 머리글 줄(한 시트에 표가 둘이면 다시 나온다)
                ci = txt.index('품목')
                st = next((txt.index(n) for n in ('점포명', '매장명') if n in txt), ci - 1)
                cols = {'store': st, 'item': ci, 'unit': txt.index('규격') if '규격' in txt else ci + 1, 'qty': txt.index('수량'),
                        'req': txt.index('요청사항') if '요청사항' in txt else -1}
                continue
            if not cols: continue
            g = lambda k: r[cols[k]] if 0 <= cols[k] < len(r) else None
            store, item, q = g('store'), g('item'), g('qty')
            if not (isinstance(store, str) and store.strip() and item is not None and str(item).strip()): continue
            q = _num(q)
            if q is None or q <= 0: continue
            unit = g('unit')
            when = fallback or day
            if want in DATE_OVERRIDE:               # 지방용차출고건: 요청사항 날짜 → 시트 위쪽 날짜 → 파일 이름 날짜
                base = day or fallback
                when = text_date(g('req'), base) or base
            out.append((when, region, brand_of(store), store, item if isinstance(item, str) else str(item),
                        unit if isinstance(unit, str) else (str(unit) if unit is not None else ''), q, name))
    wb.close()
    return [x for x in out if x[0] is not None]


if __name__ == '__main__':
    import collections
    for p in sys.argv[1:]:
        rows = read_daily(p)
        print(os.path.basename(p), len(rows), dict(collections.Counter((r[0].isoformat(), r[7]) for r in rows)))
