"""발주 누적 테이블: 날짜별 발주 파일(GSFM_발주정리시트_YYMMDD)을 날마다 쌓아 두는 표.

구글 시트 'GSFM_출고내역통합_자동화'의 '통합출고내역'을 대신한다(열도 같다: 출고일자·권역·브랜드·점포명·품목·규격·수량).
- 원본 표는 사용자 PC 의 json 파일 하나(저장소에는 넣지 않는다). 수불 자동 입력(ledger_sync)과 관리자 화면이 이 표를 읽는다.
- 관리자 화면에는 달마다 한 파일씩, 관리자 비밀번호로 암호화해 올린다(build_portal 이 부른다).

사용법:
    python tools/orders_table.py seed <표 json> <통합 xlsx>           표가 없을 때 한 번: 통합출고내역 전체를 옮겨 담는다
    python tools/orders_table.py add  <표 json> <날짜별 xlsx> [...]   그 날짜 행을 파일 내용으로 바꿔 넣는다(다시 읽으면 늦게 추가된 주문도 들어온다)
    python tools/orders_table.py info <표 json>                       날짜 범위·행 수

행 = [출고일자, 권역, 브랜드, 점포명, 품목, 규격, 수량, 원본시트, 표시, 원본파일 날짜, 출고여부, 미출고 수량]
출고여부 = 출고앱(FL RELEASE)의 직배송·배송대행 기록과 견준 결과(관리자 화면에 올릴 때마다 다시 본다):
  '출고'   그 날짜·매장 발주에 품목이 있고, 작업자가 넣은 박스에 그 품목이 들어 있다
  '미출고' 작업자가 그 매장 출고를 끝냈는데 박스에 그 품목이 없거나, 박스에 넣은 수량이 발주보다 적다(일부 출고).
           미출고 수량 = 출고앱 발주 수량 − 박스에 넣은 수량(발주 줄 수량을 넘지 않게). 전부 안 나갔으면 발주 줄 수량
  '미입력' 출고앱에 발주는 있는데 작업자가 아직 박스를 넣지 않았다
  '미등록' 출고앱에 그 날짜·매장(또는 품목)이 없다
  ''       출고앱을 쓰기 전 날짜, 중복의심 줄
표시 '중복의심' = 지방용차출고건 줄 가운데 (스크립트 checkDuplicate 와 같이) 같은 출고일자·권역에 같은 내역이 이미 있거나,
앞뒤 7일 안의 다른 날짜에 같은 내역이 있는 줄(이월 의심), 그리고 같은 파일 다른 시트에도 있는 줄. 표에는 남기되 수불 입력에는 쓰지 않는다.
"""
import sys, os, json, gzip, base64, hashlib, collections, datetime as dt
from zoneinfo import ZoneInfo

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import daily_source

KST = ZoneInfo('Asia/Seoul')
DUP = '중복의심'
CAR = '지방용차출고건'
DUP_DAYS = 7          # 지방용차출고건: 앞뒤 이만큼 안의 다른 날짜에 같은 내역이 있으면 이월(안 지운 줄)로 본다
D, Z, B, S, I, U, Q, SH, FLAG, FILE, SHIP, SHORT = range(12)
FL_CLIENT = {'수도권': '직배송', '지방권': '배송대행'}     # 권역별 출고앱 구분(출고앱을 쓰기 시작한 날짜를 볼 때만 쓴다)


def file_day(r):
    """그 행이 나온 파일의 날짜(통합 시트에서 옮긴 행은 출고일자와 같다고 본다)."""
    return r[FILE] if len(r) > FILE and r[FILE] else r[D]


def load(path):
    if not os.path.exists(path): return {'v': 1, 'files': {}, 'rows': []}
    t = json.load(open(path, encoding='utf-8'))
    for r in t['rows']:
        while len(r) <= SHORT: r.append('')
    return t


def save(t, path):
    t['rows'].sort(key=lambda r: r[D])           # 날짜순(같은 날짜 안에서는 파일에 적힌 순서 그대로)
    t['updated'] = dt.datetime.now(KST).strftime('%Y-%m-%d %H:%M')
    tmp = path + '.tmp'
    json.dump(t, open(tmp, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    os.replace(tmp, path)


def _norm(x):
    return ''.join(str(x or '').split()).upper()


def _same(r):
    return (_norm(r[S]), _norm(r[I]), _norm(r[U]), float(r[Q]))


def _carry(r):
    return (_norm(r[Z]),) + _same(r)


def seed(path, xlsx):
    import ledger_sync
    t = load(path)
    if t['rows']: raise SystemExit('표에 이미 행이 있어 옮겨 담지 않음: ' + path)
    for r in ledger_sync.load_xlsx_source(xlsx):
        t['rows'].append([r[0].isoformat(), str(r[1] or ''), str(r[2] or ''), str(r[3] or ''), str(r[4] or ''), str(r[5] or ''), float(r[6]), '', '', '', '', ''])
    t['seed'] = {'from': '통합출고내역', 'rows': len(t['rows']), 'last': max(r[D] for r in t['rows'])}
    save(t, path)
    return t


def add(path, files):
    """날짜별 파일을 읽어 그 날짜 행을 통째로 바꾼다. 돌려주는 값: 파일별 {'날짜', '행', '추가', '빠짐', '중복의심'}"""
    t = load(path)
    report = []
    for f in sorted(files, key=lambda p: str(daily_source.file_date(p) or '')):
        day = daily_source.file_date(f)
        name = os.path.splitext(os.path.basename(f))[0]
        if not day:
            report.append({'파일': name, '오류': '파일 이름에 날짜(YYMMDD)가 없음'}); continue
        day = day.isoformat()
        try:
            src = daily_source.read_daily(f)
        except Exception as e:
            report.append({'파일': name, '날짜': day, '오류': f'못 읽음: {e}'}); continue
        new = [[r[0].isoformat(), r[1], r[2], r[3], r[4], r[5], r[6], r[7], '', day, '', ''] for r in src]
        old = [r for r in t['rows'] if file_day(r) == day]
        if not new and old:                       # 빈 파일이 이미 쌓인 날짜를 지우지 않게
            report.append({'파일': name, '날짜': day, '오류': f'읽은 행이 없어 기존 {len(old)}행을 그대로 둠'}); continue
        # 중복의심(지방용차출고건만 검사): 다른 파일에서 쌓인 행 + 이 파일에서 먼저 읽은 행과 견준다
        rest = [r for r in t['rows'] if file_day(r) != day]
        seen = collections.defaultdict(set)       # (권역·점포·품목·규격·수량) → 그 내역이 있는 출고일자들
        for r in rest:
            if r[FLAG] != DUP: seen[_carry(r)].add(r[D])
        others = collections.Counter(_same(r) for r in new if r[SH] != CAR)
        for r in new:
            if r[SH] == CAR:
                days = seen.get(_carry(r), ())
                gap = lambda x: abs((dt.date.fromisoformat(x) - dt.date.fromisoformat(r[D])).days)
                if r[D] in days or others.get(_same(r)) or any(0 < gap(x) <= DUP_DAYS for x in days):
                    r[FLAG] = DUP; continue
            seen[_carry(r)].add(r[D])
        a = collections.Counter(tuple(r[:8]) for r in new)
        b = collections.Counter(tuple(r[:8]) for r in old)
        gone = list((b - a).elements()) if old and old[0][SH] else []      # 통합 시트에서 옮긴 날짜(시트 이름 없음)는 비교하지 않는다
        came = list((a - b).elements()) if old and old[0][SH] else []
        t['rows'] = rest + new
        t['files'][day] = {'name': name, 'rows': len(new), 'read': dt.datetime.now(KST).strftime('%Y-%m-%d %H:%M')}
        report.append({'파일': name, '날짜': day, '행': len(new), '처음': not old, '추가': came, '빠짐': gone,
                       '중복의심': [r for r in new if r[FLAG] == DUP]})
    save(t, path)
    return report


def source_rows(path):
    """ledger_sync 가 쓰는 모양: (date, 권역, 브랜드, 점포명, 품목, 규격, 수량). 중복의심 줄은 뺀다."""
    return [(dt.date.fromisoformat(r[D]), r[Z], r[B], r[S], r[I], r[U], r[Q]) for r in load(path)['rows']
            if r[FLAG] != DUP and r[I] and r[Q] > 0]


# ---------- 관리자 화면용: 달마다 암호화한 파일 ----------
def month_name(adm_id, month):
    import build_portal as bp
    return bp.id_hash(bp.id_hash(adm_id) + ':orders:' + month) + '.json'


def _store(x):
    """매장 이름 견주기: 띄어쓰기·대소문자 무시, '(화/금 지정배송)' 같은 괄호 덧말은 뺀다."""
    import re
    return _norm(re.sub(r'\([^)]*\)', '', str(x or '')))


def mark_shipped(t, ships):
    """발주 줄마다 출고앱 기록과 견줘 출고여부를 적는다. 출고앱 기록이 있는 날짜 범위 안의 줄만 다시 적고, 바뀐 줄 수를 돌려준다."""
    own = [s for s in ships if s.get('client') in FL_CLIENT.values() and s.get('ship_date')]
    if not own: return 0
    span = {}
    for c in FL_CLIENT.values():
        days = [s['ship_date'][:10] for s in own if s['client'] == c]
        if days: span[c] = (min(days), max(days))
    by = collections.defaultdict(list)
    for s in own: by[(s['ship_date'][:10], _store(s.get('store_name')))].append(s)
    changed = 0
    avail = {}                                      # (출고 기록, 품목) → 아직 발주 줄에 나눠 주지 않은 출고 수량
    for r in t['rows']:
        lo, hi = span.get(FL_CLIENT.get(r[Z]), ('9999', ''))
        if not (lo <= r[D] <= hi): continue            # 출고앱 기록 범위 밖(쓰기 전·아직 올리기 전)은 지난번 표시 그대로
        short = ''
        if r[FLAG] == DUP: st = ''
        else:
            item, st = _norm(r[I]), '미등록'
            for s in by.get((r[D], _store(r[S])), ()):
                want = sum(l.get('quantity') or 0 for l in s.get('lines') or [] if _norm(l.get('item')) == item)
                if not any(_norm(l.get('item')) == item for l in s.get('lines') or []): continue
                hits = [(b.get('qty') or {}).get(i) for b in (s.get('boxes') or []) for i in b.get('items') or [] if _norm(i) == item]
                if not hits:
                    now, lack = ('미출고', r[Q]) if s.get('completed_at') else ('미입력', '')
                else:
                    got = sum(q for q in hits if isinstance(q, (int, float)))
                    part = all(isinstance(q, (int, float)) for q in hits) and 0 < want - got      # 수량을 안 적은 박스가 있으면 다 나간 것으로 본다
                    if not part: now, lack = '출고', ''
                    else:                              # 같은 매장·품목 발주 줄이 여럿이면 나간 수량을 앞 줄부터 채우고 모자란 만큼만 미출고
                        k = (id(s), item)
                        left = avail.setdefault(k, got)
                        used = min(r[Q], left); avail[k] = left - used
                        now, lack = ('미출고', r[Q] - used) if r[Q] - used > 0 else ('출고', '')
                if st == '미등록' or now == '출고' or (now == '미출고' and st == '미입력'): st, short = now, lack
        if r[SHIP] != st or r[SHORT] != short: r[SHIP], r[SHORT] = st, short; changed += 1
    return changed


def publish(path, admins, out_dir, ships=None):
    """달마다 한 파일(gzip → AES-GCM). 내용이 그대로인 달은 다시 쓰지 않는다. 돌려주는 값: 관리자 데이터에 넣을 목록."""
    import build_portal as bp
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    from cryptography.hazmat.primitives import hashes
    import secrets
    t = load(path)
    if ships is not None and mark_shipped(t, ships): save(t, path)
    months = collections.defaultdict(list)
    for r in t['rows']: months[r[D][:7]].append(r)
    b64 = lambda x: base64.b64encode(x).decode()
    wrote = 0
    for adm in admins:
        salt = hashlib.sha256(('freshline-salt:' + adm['id'].strip()).encode('utf-8')).digest()[:16]
        key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=bp.ITER).derive(adm['pw'].encode('utf-8'))
        for m, rows in months.items():
            plain = json.dumps({'month': m, 'rows': rows}, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
            digest = hashlib.sha256(plain).hexdigest()
            out = os.path.join(out_dir, month_name(adm['id'], m))
            try:
                if json.load(open(out)).get('sum') == hashlib.sha256((digest + b64(key)).encode()).hexdigest(): continue
            except Exception: pass
            iv = secrets.token_bytes(12)
            ct = AESGCM(key).encrypt(iv, gzip.compress(plain, 9, mtime=0), None)
            # sum: 내용이 바뀌었는지 보는 값(열쇠를 섞어 만든 해시라 내용을 짐작할 수 없다)
            json.dump({'v': 2, 'gz': 1, 'iter': bp.ITER, 'salt': b64(salt), 'iv': b64(iv), 'ct': b64(ct),
                       'sum': hashlib.sha256((digest + b64(key)).encode()).hexdigest()}, open(out, 'w'))
            wrote += 1
    days = sorted({r[D] for r in t['rows']})
    return {'months': {m: len(v) for m, v in sorted(months.items())}, 'first': days[0] if days else None, 'last': days[-1] if days else None,
            'updated': t.get('updated'), 'rows': len(t['rows']),
            'ship_from': min((r[D] for r in t['rows'] if r[SHIP]), default=None)}, wrote


def fmt_add(report):
    out = []
    line = lambda r: f"{r[S]} | {r[I]} {r[U]} {r[Q]:g} ({r[SH]})"
    for x in report:
        if x.get('오류'):
            out.append(f"[발주 누적] {x['파일']}: {x['오류']}"); continue
        out.append(f"[발주 누적] {x['날짜']} {x['파일']}: {x['행']}행" + (' (처음 읽음)' if x['처음'] else f" / 지난번보다 추가 {len(x['추가'])}행 · 빠짐 {len(x['빠짐'])}행") + (f" / 중복의심 {len(x['중복의심'])}행" if x['중복의심'] else ''))
        for r in x['추가']: out.append('  > 추가: ' + line(r))
        for r in x['빠짐']: out.append('  < 빠짐: ' + line(r) + '  ← 이미 수불 엑셀에 들어갔다면 직접 지워야 함')
        for r in x['중복의심']: out.append('  ~ 중복의심(수불 입력에서 제외): ' + line(r))
    return '\n'.join(out)


if __name__ == '__main__':
    cmd, path, rest = sys.argv[1], sys.argv[2], sys.argv[3:]
    if cmd == 'seed':
        t = seed(path, rest[0]); print(f"[발주 누적] 통합출고내역 {len(t['rows'])}행을 옮겨 담음 (마지막 날짜 {t['seed']['last']})")
    elif cmd == 'add':
        print(fmt_add(add(path, rest)))
    elif cmd == 'info':
        t = load(path); days = sorted({r[D] for r in t['rows']})
        print(f"[발주 누적] {len(t['rows'])}행, {days[0] if days else '-'} ~ {days[-1] if days else '-'}, 마지막 갱신 {t.get('updated', '-')}")
    else:
        raise SystemExit(__doc__)
