"""출고내역 자동 입력을 한 번에 돌린다(ledger-input 스킬의 2~5단계를 고정 명령 하나로).

예약 작업이 매번 같은 글자의 명령으로 부를 수 있게 만든 겉껍질이다. 무엇을 엑셀에 넣을지는 예전 그대로
orders_table.py · ledger_sync.py 가 정한다(이 파일은 그 도구들을 같은 인자로 부르고, 앞뒤의 파일 복사·되돌려 쓰기만 한다).

    python C:\\dev\\FreshLine-Stock-Dashboard\\tools\\run_ledger.py            오늘 파일(월요일이면 토·일 파일도)
    python C:\\dev\\FreshLine-Stock-Dashboard\\tools\\run_ledger.py 261205     날짜(YYMMDD)를 더 넣을 때
    ... --dry                                                                 엑셀·상태·기록·누적 테이블·출고앱을 건드리지 않고 미리보기

차례
 1. 발주 파일 찾기: PC 에 연결된 구글 드라이브(G:)에서 GSFM_발주정리시트_YYMMDD 를 찾는다. 없으면 방금 Drive 커넥터로
    내려받은 파일(…/tool-results/*.xlsx, 최근 30분) 가운데 시트 위쪽 날짜가 그 날짜인 것을 쓴다.
 2. 작업 폴더(C:/dev/gsfm-run/ledger)를 비우고 설정·상태·수불 엑셀을 복사한다.
 3. orders_table.py add → ships → ledger_sync.py --apply → orders_table.py push
 4. 입력이 1건 이상인 고객사의 엑셀만 원래 자리에 덮어쓴다(그사이 원본이 바뀌었거나 열려 있으면 '거절').
 5. 상태 파일을 쓰고 기록 파일 끝에 실행 출력을 덧붙인다.
맨 끝 줄 '결과: 완료 | 일부 실패 | 건너뜀 | 실패' 가 보고 제목이다.
"""
import sys, os, re, json, glob, shutil, subprocess, time, datetime as dt

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
B = 'C:/Users/sanco/OneDrive/바탕 화면/GSFM_정기업무'
OUT = B + '/Claude outputs/4_자동화_작업파일'
CONFIG, STATE, LOG, TABLE = OUT + '/고객사조회_설정.json', OUT + '/출고자동입력_상태.json', OUT + '/출고자동입력_기록.txt', OUT + '/발주누적.json'
R = 'C:/dev/gsfm-run/ledger'
CUTOVER = '2026-12-02'            # 고정: 이 출고일부터 실제 출고 기준
PREFIX = 'GSFM_발주정리시트_'
DRIVE_GLOBS = ('G:/.shortcut-targets-by-id/*/*/', 'G:/.shortcut-targets-by-id/*/*/*/', 'G:/.shortcut-targets-by-id/*/*/*/*/','G:/내 드라이브/', 'G:/내 드라이브/*/', 'G:/내 드라이브/*/*/')
DOWNLOADS = os.path.expanduser('~/.claude/projects/*/*/tool-results/*.xlsx')
DOWNLOAD_MINUTES = 30

lines = []
def say(*a):
    s = ' '.join(str(x) for x in a)
    lines.append(s); print(s, flush=True)

def kst_now():
    return dt.datetime.now(dt.timezone.utc) + dt.timedelta(hours=9)

def tool(*args):
    """같은 폴더의 도구를 부른다. (종료 코드, 출력)"""
    env = dict(os.environ, PYTHONUTF8='1', PYTHONWARNINGS='ignore')
    p = subprocess.run([sys.executable, *args], cwd=REPO, env=env, capture_output=True, text=True, encoding='utf-8', errors='replace')
    out = '\n'.join(l for l in (p.stdout + p.stderr).splitlines() if 'UserWarning' not in l and 'warn(msg)' not in l).strip()
    return p.returncode, out

def git(*args):
    p = subprocess.run(['git', *args], cwd=REPO, capture_output=True, text=True, encoding='utf-8', errors='replace')
    return p.returncode, (p.stdout + p.stderr).strip()

def top_date(path):
    """발주 파일의 시트 위쪽 날짜(내려받은 파일이 어느 날짜 것인지 확인용). 발주 파일 모양이 아니면 None"""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return None
    try:
        for name in wb.sheetnames:
            if re.sub(r'\s', '', name) not in ('오전배송1차(냉장냉동)', '배송대행'): continue
            for i, r in enumerate(wb[name].iter_rows(values_only=True)):
                if i > 15: break
                d = next((c for c in r[:20] if isinstance(c, dt.datetime)), None)
                if d: return d.date()
    finally:
        wb.close()
    return None

def find_file(ymd, day):
    """(경로, 어디서) 또는 (None, 이유)"""
    name = PREFIX + ymd
    hits = []
    for g in DRIVE_GLOBS:
        for p in glob.glob(g + name + '*'):
            stem = os.path.basename(p)
            if stem.lower().endswith('.xlsx'): stem = stem[:-5]
            if stem == name and os.path.isfile(p): hits.append(p)      # 사본·'(1)'·다른 제목은 쓰지 않는다
    if hits:
        return max(hits, key=os.path.getmtime), '구글 드라이브(G:)'
    recent = [p for p in glob.glob(DOWNLOADS) if time.time() - os.path.getmtime(p) <= DOWNLOAD_MINUTES * 60]
    for p in sorted(recent, key=os.path.getmtime, reverse=True):
        if top_date(p) == day: return p, '방금 내려받은 파일'
    return None, 'G: 에서 못 찾음'

def main(argv):
    dry = '--dry' in argv
    extra = [a for a in argv if re.fullmatch(r'\d{6}', a)]
    now = kst_now()
    today = now.date()
    days = [today]
    if today.weekday() == 0: days = [today - dt.timedelta(days=2), today - dt.timedelta(days=1), today]     # 월요일: 토·일 파일도
    want = {d.strftime('%y%m%d'): d for d in days}
    for y in extra: want[y] = dt.date(2000 + int(y[:2]), int(y[2:4]), int(y[4:]))
    say(f"출고내역 자동 입력 {now.strftime('%Y-%m-%d %H:%M')}" + ('  [미리보기 - 아무것도 고치지 않음]' if dry else ''))

    # 1. 발주 파일
    found = {}
    for ymd, day in sorted(want.items()):
        p, how = find_file(ymd, day)
        if p:
            found[ymd] = p
            say(f"[발주 파일] {PREFIX}{ymd}: {how}, 수정 {time.strftime('%m-%d %H:%M', time.localtime(os.path.getmtime(p)))}")
        else:
            say(f"[발주 파일] {PREFIX}{ymd}: {how}" + ('' if day == today or ymd in extra else ' (주말 파일 없음 - 건너뜀)'))
    ty = today.strftime('%y%m%d')
    if ty not in found and not any(y in found for y in extra):
        say('결과: 건너뜀 (오늘 발주 파일 없음)')
        return

    # 2. 작업 폴더
    if os.path.isdir(R): shutil.rmtree(R)
    os.makedirs(R + '/daily')
    daily = []
    for ymd, p in sorted(found.items()):
        t = f'{R}/daily/{PREFIX}{ymd}.xlsx'
        shutil.copy2(p, t); daily.append(t)
    shutil.copy2(CONFIG, R + '/config.json')
    if os.path.exists(STATE):
        shutil.copy2(STATE, R + '/state.json'); shutil.copy2(STATE, R + '/state_before.json')
    cfg = json.load(open(R + '/config.json', encoding='utf-8'))
    files, mtimes = {}, {}                     # 고객사 id → 엑셀 상대 경로
    for c in cfg:
        if not (isinstance(c, dict) and 'sync' in c and c.get('file')): continue
        f = c['file']
        if not os.path.exists(os.path.join(B, f)):
            say(f"[파일 없음] {c.get('id')}: 엑셀이 없어 이 고객사는 뺌"); continue
        files[c['id']] = f
        if f in mtimes: continue
        for d in ('base', 'orig'):
            t = os.path.join(R, d, f)
            os.makedirs(os.path.dirname(t), exist_ok=True)
            shutil.copy2(os.path.join(B, f), t)
        mtimes[f] = os.path.getmtime(os.path.join(B, f))
    json.dump(mtimes, open(R + '/mtimes.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    table = TABLE
    if dry:                                    # 미리보기는 누적 테이블 사본에 쌓는다
        table = R + '/table.json'
        if os.path.exists(TABLE): shutil.copy2(TABLE, table)
    if not os.path.exists(table):
        say("결과: 실패 (발주 누적 테이블이 없음 - 통합 구글 시트로 seed 를 먼저 해야 함)"); return

    # 3. 도구 저장소 상태(읽기만)
    rc, out = git('status', '--porcelain')
    if out: say('[저장소] 로컬 변경이 있음(그대로 써서 진행):', out.replace('\n', ' / '))
    rc, out = git('pull', '--ff-only', '-q')
    if rc: say('[저장소] 최신으로 맞추지 못함(그대로 진행):', out.splitlines()[-1] if out else rc)

    # 4. 실행
    rc, out = tool('tools/orders_table.py', 'add', table, *daily)
    say(out)
    if rc or '못 읽음' in out or '파일 이름에 날짜' in out:
        return finish('실패 (발주 누적 테이블 갱신 오류 - 엑셀은 건드리지 않음)', dry)
    rc, out = tool('tools/orders_table.py', 'ships', R + '/ships.json')
    say(out)
    if rc:
        return finish('실패 (출고앱 출고 기록을 받지 못함 - 엑셀은 건드리지 않음)', dry)
    # 두투미 배송현황 거래처 표(CJ특판 매장) — 출고앱 매장명에 '특판' 표시를 빠뜨린 매장을 가려낸다(읽기만)
    special = next((os.path.join(B, c['fee']['source']['file']) for c in cfg if isinstance(c, dict) and c.get('kind') == 'single_ledger' and c.get('sync')
                    and ((c.get('fee') or {}).get('source') or {}).get('file')), None)
    rc, out = tool('tools/ledger_sync.py', R + '/base', R + '/config.json', table, R + '/state.json',
                   '--shipped', R + '/ships.json', '--cutover', CUTOVER, '--apply', *(['--special', special] if special else []))
    say(out)
    if rc:
        return finish('실패 (수불 입력 오류 - 엑셀은 건드리지 않음)', dry)
    sync_out = out
    push_fail = False
    if dry:
        say('[발주 누적] 미리보기라 출고앱으로 올리지 않음')
    else:
        rc, out = tool('tools/orders_table.py', 'push', table)
        say(out if not rc else '[발주 누적] 출고앱 발주 통합 조회 갱신 실패: ' + (out.splitlines()[-1] if out else str(rc)))
        push_fail = bool(rc)

    # 5. 되돌려 쓰기: 입력이 1건 이상인 고객사의 엑셀만
    entered = {m.group(1): int(m.group(2)) for m in re.finditer(r'^\[(.+?)\] .*?입력 (\d+)건', sync_out, re.M)}
    todo = sorted({files[cid] for cid, n in entered.items() if n > 0 and cid in files})
    rejected = {}
    say('')
    for f in todo:
        src, dst = os.path.join(R, 'base', f), os.path.join(B, f)
        who = ', '.join(cid for cid, x in files.items() if x == f)
        if dry:
            say(f'[되돌려 쓰기] 미리보기라 쓰지 않음: {who} ({os.path.basename(f)})'); continue
        try:
            if os.path.getmtime(dst) != mtimes[f]:
                raise RuntimeError('그사이 원본 엑셀이 바뀜')
            tmp = dst + '.tmp_ledger'
            shutil.copyfile(src, tmp)
            os.replace(tmp, dst)                # 엑셀이 열려 있으면 여기서 막힌다
            if os.path.getsize(dst) != os.path.getsize(src): raise RuntimeError('쓴 파일 크기가 다름')
            say(f'[되돌려 쓰기] 완료: {who} ({os.path.basename(f)})')
        except Exception as e:
            try:
                if os.path.exists(dst + '.tmp_ledger'): os.remove(dst + '.tmp_ledger')
            except OSError: pass
            why = '엑셀이 열려 있어 쓰지 못함' if isinstance(e, PermissionError) else str(e)
            rejected[f] = why
            say(f'[되돌려 쓰기] 거절: {who} ({os.path.basename(f)}) - {why}. 이 고객사는 넣지 않은 것으로 되돌림')
    if not todo: say('[되돌려 쓰기] 입력된 줄이 없어 엑셀을 쓰지 않음')
    if rejected and os.path.exists(R + '/state.json'):
        st = json.load(open(R + '/state.json', encoding='utf-8'))
        before = json.load(open(R + '/state_before.json', encoding='utf-8')) if os.path.exists(R + '/state_before.json') else {}
        for cid, f in files.items():
            if f not in rejected: continue
            if cid in before: st[cid] = before[cid]
            else: st.pop(cid, None)
        json.dump(st, open(R + '/state.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    if not dry and os.path.exists(R + '/state.json'):
        shutil.copyfile(R + '/state.json', STATE)
    done = sum(n for cid, n in entered.items() if files.get(cid) not in rejected)
    say(f"[합계] 입력 {done}건" + (f" / 거절 {len(rejected)}개 파일" if rejected else ''))
    finish('일부 실패' if rejected or push_fail else '완료', dry)

def finish(result, dry):
    say('결과: ' + result)
    open(R + '/run.txt', 'w', encoding='utf-8').write('\n'.join(lines) + '\n')
    if not dry:
        with open(LOG, 'a', encoding='utf-8') as f:
            f.write('\n===== ' + kst_now().strftime('%Y-%m-%d %H:%M') + ' =====\n' + '\n'.join(lines[1:]) + '\n')

if __name__ == '__main__':
    try: sys.stdout.reconfigure(encoding='utf-8')
    except Exception: pass
    try:
        main(sys.argv[1:])
    except Exception as e:
        import traceback
        say(traceback.format_exc())
        say(f'결과: 실패 (도구 오류: {e} - 엑셀은 이 뒤로 건드리지 않음)')
