"""발주 누적 테이블: 날짜별 발주 파일(GSFM_발주정리시트_YYMMDD)을 날마다 쌓아 두는 표.

구글 시트 'GSFM_출고내역통합_자동화'의 '통합출고내역'을 대신한다(열도 같다: 출고일자·권역·브랜드·점포명·품목·규격·수량).
- 원본 표는 사용자 PC 의 json 파일 하나(저장소에는 넣지 않는다). 수불 자동 입력(ledger_sync)과 재고 페이지의 고객사별 발주내역이 이 표를 읽는다.
- 화면으로 보는 곳은 출고앱(FL RELEASE)의 '발주 통합 조회'다. push 로 줄을 올리면 출고앱이 박스 입력과 견줘 출고여부를 붙인다
  (2026-12-01: 재고 페이지 관리자 화면에 있던 '발주 누적 내역'을 출고앱으로 옮겼다).

사용법:
    python tools/orders_table.py seed <표 json> <통합 xlsx>           표가 없을 때 한 번: 통합출고내역 전체를 옮겨 담는다
    python tools/orders_table.py add  <표 json> <날짜별 xlsx> [...]   그 날짜 행을 파일 내용으로 바꿔 넣는다(다시 읽으면 늦게 추가된 주문도 들어온다)
    python tools/orders_table.py push <표 json> [YYYY-MM-DD ...|--all] 출고앱 '발주 통합 조회'로 올린다(날짜 없으면 최근 7일 파일)
    python tools/orders_table.py ships <저장할 json>                  출고앱 출고 기록을 내려받는다(실제 출고 기준 수불 입력용)
    python tools/orders_table.py info <표 json>                       날짜 범위·행 수

행 = [출고일자, 권역, 브랜드, 점포명, 품목, 규격, 수량, 원본시트, 표시, 원본파일 날짜]  (뒤에 더 있는 칸은 예전 버전이 남긴 것으로 쓰지 않는다)
표시 '중복의심' = 지방용차출고건 줄 가운데 (스크립트 checkDuplicate 와 같이) 같은 출고일자·권역에 같은 내역이 이미 있거나,
앞뒤 7일 안의 다른 날짜에 같은 내역이 있는 줄(이월 의심), 그리고 같은 파일 다른 시트에도 있는 줄. 표에는 남기되 수불 입력에는 쓰지 않는다.
"""
import sys, os, json, collections, datetime as dt
from zoneinfo import ZoneInfo

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import daily_source

KST = ZoneInfo('Asia/Seoul')
DUP = '중복의심'
CAR = '지방용차출고건'
DUP_DAYS = 7          # 지방용차출고건: 앞뒤 이만큼 안의 다른 날짜에 같은 내역이 있으면 이월(안 지운 줄)로 본다
D, Z, B, S, I, U, Q, SH, FLAG, FILE = range(10)


def file_day(r):
    """그 행이 나온 파일의 날짜(통합 시트에서 옮긴 행은 출고일자와 같다고 본다)."""
    return r[FILE] if len(r) > FILE and r[FILE] else r[D]


def load(path):
    if not os.path.exists(path): return {'v': 1, 'files': {}, 'rows': []}
    t = json.load(open(path, encoding='utf-8'))
    for r in t['rows']:
        while len(r) <= FILE: r.append('')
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
        t['rows'].append([r[0].isoformat(), str(r[1] or ''), str(r[2] or ''), str(r[3] or ''), str(r[4] or ''), str(r[5] or ''), float(r[6]), '', '', ''])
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
        new = [[r[0].isoformat(), r[1], r[2], r[3], r[4], r[5], r[6], r[7], '', day] for r in src]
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


# ---------- 출고앱(FL RELEASE) '발주 통합 조회'로 올리기 ----------
PUSH_DAYS = 7          # 날짜를 주지 않으면 최근 이만큼의 파일 날짜를 다시 올린다
PUSH_CHUNK = 3000      # 한 번에 보내는 줄 수(날짜는 쪼개지 않는다)


def push(path, days=None, everything=False, url=None, env=None):
    """발주 누적 테이블의 줄을 출고앱 /api/orders 로 보낸다(파일 날짜 단위로 통째로 바꿔 넣는다). 돌려주는 값: (날짜 수, 줄 수)"""
    import urllib.request
    import build_portal as bp
    conf = dict(bp.RELEASE)
    if env: conf['env'] = env                  # 로컬 시험용: 다른 열쇠 파일
    token = next(l.split('=', 1)[1].strip().strip('"') for l in open(conf['env'], encoding='utf-8-sig') if l.startswith('IMPORT_TOKEN='))
    t = load(path)
    by = collections.defaultdict(list)
    for r in t['rows']: by[file_day(r)].append(r)
    if everything: want = sorted(by)
    elif days: want = sorted(days)
    else:
        last = max(by) if by else None
        lo = (dt.date.fromisoformat(last) - dt.timedelta(days=PUSH_DAYS - 1)).isoformat() if last else ''
        want = sorted(d for d in by if d >= lo)
    sent_days = sent_rows = 0
    batch, size = [], 0
    def flush():
        nonlocal batch, size, sent_days, sent_rows
        if not batch: return
        rows = [{'d': r[D], 'fd': fd, 'z': r[Z], 'b': r[B], 's': r[S], 'i': r[I], 'u': r[U], 'q': r[Q], 'sh': r[SH], 'f': r[FLAG]}
                for fd in batch for r in by.get(fd, []) if str(r[S]).strip() and str(r[I]).strip()]     # 점포명·품목이 빈 줄은 출고앱이 받지 않는다
        req = urllib.request.Request((url or conf['url']).rstrip('/') + '/api/orders', method='POST',
                                     data=json.dumps({'fileDates': batch, 'rows': rows}, ensure_ascii=False).encode('utf-8'),
                                     headers={'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json'})
        with urllib.request.urlopen(req, timeout=120) as res:
            got = json.load(res)
        if got.get('rows') != len(rows): raise RuntimeError(f"출고앱이 받은 줄 수가 다름: 보냄 {len(rows)}, 받음 {got.get('rows')}")
        sent_days += len(batch); sent_rows += len(rows)
        batch, size = [], 0
    for fd in want:
        n = len(by.get(fd, []))
        if batch and size + n > PUSH_CHUNK: flush()
        batch.append(fd); size += n
    flush()
    return sent_days, sent_rows


if __name__ == '__main__':
    cmd, path, rest = sys.argv[1], sys.argv[2], sys.argv[3:]
    if cmd == 'seed':
        t = seed(path, rest[0]); print(f"[발주 누적] 통합출고내역 {len(t['rows'])}행을 옮겨 담음 (마지막 날짜 {t['seed']['last']})")
    elif cmd == 'add':
        print(fmt_add(add(path, rest)))
    elif cmd == 'push':
        url = rest[rest.index('--url') + 1] if '--url' in rest else None
        env = rest[rest.index('--env') + 1] if '--env' in rest else None
        days = [x for i, x in enumerate(rest) if not x.startswith('--') and (i == 0 or rest[i - 1] not in ('--url', '--env'))]
        n, m = push(path, days, '--all' in rest, url, env)
        print(f"[발주 누적] 출고앱 발주 통합 조회로 올림: 파일 날짜 {n}일 · {m}줄")
    elif cmd == 'ships':                              # 출고앱 기록 전체를 파일로(수불 입력의 --shipped 에 쓴다)
        import build_portal as bp
        ships = bp.release_fetch(dict(bp.RELEASE))
        json.dump(ships, open(path, 'w', encoding='utf-8'), ensure_ascii=False)
        print(f"[출고앱] 출고 기록 {len(ships)}건 받음")
    elif cmd == 'info':
        t = load(path); days = sorted({r[D] for r in t['rows']})
        print(f"[발주 누적] {len(t['rows'])}행, {days[0] if days else '-'} ~ {days[-1] if days else '-'}, 마지막 갱신 {t.get('updated', '-')}")
    else:
        raise SystemExit(__doc__)
