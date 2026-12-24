"""고객사 재고 페이지 업데이트를 한 번에 돌린다(dashboard-update 스킬의 1~6단계를 고정 명령 하나로).

예약 작업이 매번 같은 글자의 명령으로 부를 수 있게 만든 겉껍질이다. 데이터는 예전 그대로 build_portal.py 가 만든다.

    python C:\\dev\\FreshLine-Stock-Dashboard\\tools\\run_portal.py          만들고 올리고 배포까지 확인
    python C:\\dev\\FreshLine-Stock-Dashboard\\tools\\run_portal.py --dry    만들어 보기만(커밋·푸시하지 않고 만든 파일도 되돌린다)

차례: 엑셀 파일 확인 → 저장소 준비(main, 최신) → build_portal.py → docs/portal/data/*.json 만 커밋·푸시
      → 원격 커밋·바뀐 파일 확인 → 실제 페이지의 데이터 파일이 올린 내용과 같아질 때까지(3분) 확인 → 고객사별 한 줄 보고
맨 끝 줄 '결과: 완료 | 변경 없음 | 일부 실패 | 실패' 가 보고 제목이다. 아이디·비밀번호는 출력하지 않는다.
"""
import sys, os, ast, json, subprocess, time, datetime as dt

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
B = 'C:/Users/sanco/OneDrive/바탕 화면/GSFM_정기업무'
CONFIG = B + '/Claude outputs/4_자동화_작업파일/고객사조회_설정.json'
DATA = 'docs/portal/data'
PAGES = 'https://jasmine4848.github.io/FreshLine-Stock-Dashboard/portal/data'
WAIT_SECONDS = 180

def say(*a):
    print(' '.join(str(x) for x in a), flush=True)

def kst_now():
    return dt.datetime.now(dt.timezone.utc) + dt.timedelta(hours=9)

def sh(*args):
    p = subprocess.run(list(args), cwd=REPO, capture_output=True, text=True, encoding='utf-8', errors='replace')
    return p.returncode, (p.stdout + p.stderr).strip()

def git(*args):
    return sh('git', *args)

def changed():
    p = subprocess.run(['git', '-c', 'core.quotepath=false', 'status', '--porcelain'], cwd=REPO, capture_output=True, text=True, encoding='utf-8', errors='replace')
    return [l[3:].strip().strip('"') for l in p.stdout.splitlines() if l.strip()]     # 줄 앞 두 글자가 상태, 넷째 글자부터 경로

def main(argv):
    dry = '--dry' in argv
    say(f"고객사 재고 업데이트 {kst_now().strftime('%Y-%m-%d %H:%M')}" + ('  [미리보기 - 올리지 않음]' if dry else ''))
    cfg = json.load(open(CONFIG, encoding='utf-8'))
    clients = [c for c in cfg if isinstance(c, dict) and c.get('kind') != 'admin']
    admins = [c for c in cfg if isinstance(c, dict) and c.get('kind') == 'admin']
    problems = []

    # 1. 파일 확인
    ids = []
    for c in clients:
        if not (c.get('file') and os.path.exists(os.path.join(B, c['file']))):
            problems.append(f"{c.get('name')}: 엑셀 파일이 없어 뺌"); continue
        src = (c.get('fee') or {}).get('source') if isinstance(c.get('fee'), dict) else None
        if isinstance(src, dict) and src.get('file') and not os.path.exists(os.path.join(B, src['file'])):
            say(f"[참고] {c.get('name')}: 배송현황 파일이 없어 배송료 칸 없이 진행")
        ids.append(c['id'])

    # 2. 저장소 준비
    ch = changed()
    if ch and all(p.replace('\\', '/').startswith(DATA + '/') for p in ch):
        git('checkout', '--', DATA); ch = changed()
    if ch:
        say('[저장소] 로컬 변경:', ' / '.join(ch))
        say('결과: 실패 (저장소에 로컬 변경이 있어 중단. 페이지는 이전 내용 그대로)'); return
    rc, out = git('checkout', '-q', 'main')
    if not rc: rc, out = git('pull', '--ff-only', '-q')
    if rc:
        say('결과: 실패 (저장소를 최신으로 맞추지 못함: ' + (out.splitlines()[-1] if out else str(rc)) + '. 페이지는 이전 내용 그대로)'); return

    # 3. 데이터 만들기
    env = dict(os.environ, PYTHONUTF8='1', PYTHONWARNINGS='ignore')
    def build():
        p = subprocess.run([sys.executable, 'tools/build_portal.py', B, CONFIG, DATA, *ids], cwd=REPO, env=env,
                           capture_output=True, text=True, encoding='utf-8', errors='replace')
        return p.returncode, p.stdout, p.stderr
    rc, out, err = build()
    if 'tzdata' in err:
        subprocess.run([sys.executable, '-m', 'pip', 'install', '-q', 'tzdata'], cwd=REPO, capture_output=True)
        rc, out, err = build()
    built, admin_ok = {}, []
    for l in out.splitlines():
        if any(w in l for w in ('실패', '비밀번호 없음', '배송현황 파일을 못 읽어', '용차 줄', '배송료 계산 못 함')):
            for c in cfg:                                  # 아이디 대신 화면 이름으로
                if isinstance(c, dict) and c.get('id'): l = l.replace(repr(c['id']), repr(c.get('name', '')))
            problems.append(l.strip())
        try: v = ast.literal_eval(l.strip())
        except Exception: continue
        if not isinstance(v, tuple) or not v: continue
        if len(v) >= 3 and isinstance(v[2], list): built[v[0]] = v
        elif len(v) == 2 and '관리자' in str(v[1]): admin_ok.append(v[0])
    if rc:
        last = [x for x in err.splitlines() if x.strip() and 'Warning' not in x and 'warn(' not in x]
        git('checkout', '--', DATA)
        say('결과: 실패 (데이터 생성 오류: ' + (last[-1].strip() if last else str(rc)) + '. 페이지는 이전 내용 그대로)'); return
    for c in clients:
        if c['id'] in ids and c['id'] not in built and c.get('portal') is not False and not any(str(c.get('name')) in p for p in problems):
            problems.append(f"{c.get('name')}: 데이터가 만들어지지 않음")

    report(cfg, clients, built)

    ch = changed()
    other = [p for p in ch if not (p.replace('\\', '/').startswith(DATA + '/') and p.endswith('.json'))]
    if other:
        git('checkout', '--', DATA)
        say('결과: 실패 (데이터 파일 말고 다른 변경이 생겨 중단: ' + ' / '.join(other) + '. 페이지는 이전 내용 그대로)'); return
    if dry:
        git('checkout', '--', DATA)
        say(f'[미리보기] 바뀔 파일 {len(ch)}개. 올리지 않고 되돌림')
        for p in problems: say('[문제]', p)
        say('결과: 미리보기 끝'); return
    if not ch:
        for p in problems: say('[문제]', p)
        say('결과: ' + ('일부 실패' if problems else '변경 없음')); return

    # 4. 올리기
    git('config', 'user.name', 'Jasmine4848'); git('config', 'user.email', 'contact@gsfm.kr')
    git('add', '--', *[p for p in ch])
    rc, out = git('commit', '-q', '-m', f"고객사 재고 업데이트 ({kst_now().strftime('%Y-%m-%d %H:%M')})")
    if rc:
        say('결과: 실패 (커밋 오류: ' + (out.splitlines()[-1] if out else str(rc)) + '. 페이지는 이전 내용 그대로)'); return
    rc, out = git('push', '-q', 'origin', 'main')
    if rc:
        git('pull', '--rebase', '-q')
        rc, out = git('push', '-q', 'origin', 'main')
    if rc:
        say('결과: 실패 (푸시 거절: ' + (out.splitlines()[-1] if out else str(rc)) + '. 페이지는 이전 내용 그대로)'); return

    # 5. 반영 확인
    head = git('rev-parse', 'HEAD')[1].strip()
    remote = git('ls-remote', 'origin', 'main')[1].split()
    if not remote or remote[0] != head: problems.append('원격 저장소의 커밋이 방금 올린 커밋과 다름')
    sys.path.insert(0, HERE)
    import build_portal as bp
    names = {os.path.basename(x) for x in git('show', '--name-only', '--format=', 'HEAD')[1].split()}
    for c in clients:
        if c['id'] in built and bp.id_hash(c['id']) + '.json' not in names: problems.append(f"{c.get('name')}: 올린 커밋에 데이터 파일이 없음")
    for a in admins:
        if bp.id_hash(a['id']) + '.json' not in names: problems.append('관리자 화면: 올린 커밋에 데이터 파일이 없음')
    say(f'[올림] 데이터 파일 {len(names)}개, 커밋 {head[:7]}')
    # 배포 확인: 실제 페이지에서 받은 데이터 파일이 방금 올린 파일과 글자 하나까지 같은지 본다
    # (gh 는 이 PC 의 파이썬에서 부르면 로그인 정보를 못 읽어 쓰지 않는다)
    import urllib.request
    want = sorted(n for n in names if n.endswith('.json'))
    left, t0 = list(want), time.time()
    while True:
        still = []
        for n in left:
            try:
                req = urllib.request.Request(f'{PAGES}/{n}?t={int(time.time())}', headers={'Cache-Control': 'no-cache'})
                live = urllib.request.urlopen(req, timeout=30).read()
                if live != open(os.path.join(REPO, DATA, n), 'rb').read(): still.append(n)
            except Exception:
                still.append(n)
        left = still
        if not left or time.time() - t0 > WAIT_SECONDS: break
        time.sleep(15)
    if not left: say(f'[배포] 성공 (페이지의 데이터 파일 {len(want)}개가 올린 내용과 같음)')
    else: problems.append(f'페이지 배포가 3분 안에 끝나지 않음(아직 이전 내용인 파일 {len(left)}개)')
    for p in problems: say('[문제]', p)
    say('결과: ' + ('일부 실패' if problems else '완료'))

def report(cfg, clients, built):
    """고객사별 한 줄(stock_only·test 계정은 줄을 따로 쓰지 않는다). 탄천갈매기는 품목별 박스 수도."""
    won = lambda n: f'{int(round(n)):,}원'
    for c in clients:
        v = built.get(c['id'])
        if not v or c.get('stock_only') or c.get('test'): continue
        stock = v[2]
        out = [s[0] for s in stock if s[3] == '품절']
        soon = [s[0] for s in stock if s[3] == '품절 예정']
        fee = v[3] if len(v) > 3 and isinstance(v[3], dict) else None
        fee_txt = f"{won(fee.get('total', 0))} ({fee.get('from')} ~ {fee.get('to')})" if fee else '없음'
        if fee and fee.get('unknown'): fee_txt += f" · 배송료 모르는 매장 {len(fee['unknown'])}곳"
        say(f"- {c.get('name')} | 기준일 {v[1]} | 품절: {', '.join(out) or '없음'} | 품절 예정: {', '.join(soon) or '없음'} | 배송료 {fee_txt}")
    tc = next((c for c in clients if c['id'] == '탄천갈매기'), None)
    if tc and tc['id'] in built:
        try:
            sys.path.insert(0, HERE)
            import warnings; warnings.filterwarnings('ignore')
            import build_portal as bp
            asof, stock, rows = bp.build(tc, B)[:3]
            say('[탄천갈매기 박스 수]')
            for s in stock:
                box = int(s['수량'] // s['입수']) if s.get('입수') else None
                say(f"  {s['품목']}: {box if box is not None else '-'}박스 ({s['수량']:g}{s['단위']}) {s['상태']}")
        except Exception as e:
            say(f'[탄천갈매기 박스 수] 계산하지 못함: {e}')
    so = [c for c in clients if c.get('stock_only')]
    if so: say('탄천 점주용 계정도 갱신됨' if all(c['id'] in built for c in so) else '탄천 점주용 계정 갱신 실패')

if __name__ == '__main__':
    try: sys.stdout.reconfigure(encoding='utf-8')
    except Exception: pass
    try:
        main(sys.argv[1:])
    except Exception as e:
        import traceback
        say(traceback.format_exc())
        say(f'결과: 실패 (도구 오류: {e})')
