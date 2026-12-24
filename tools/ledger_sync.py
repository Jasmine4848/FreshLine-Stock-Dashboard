"""통합 출고 시트 → 고객사 수불 엑셀 '출고내역' 자동 입력.

사용법:
    python tools/ledger_sync.py <GSFM_정기업무 폴더> <설정 json> <원본: 발주 누적 json 또는 통합 xlsx> <상태 json> [--apply] [--today YYYY-MM-DD]
                                [--shipped <출고앱 기록 json> --cutover YYYY-MM-DD] [--special <두투미 배송현황 xlsm>]

원칙 (보수적으로):
- 엑셀에 이미 있는 행은 절대 고치거나 지우지 않는다. 새 행만 맨 아래에 붙인다.
- 고객사별 '처리한 날짜'(상태 파일, 처음엔 엑셀 출고내역의 마지막 날짜) 다음 날부터만 넣는다.
- 품목·매장이 확실한 행(자동)만 넣는다. 추정·보류 행은 넣지 않고 보고한다.
- 넣으면 현재고가 마이너스가 되는 출고는 미출고일 수 있으므로 넣지 않고 보고한다.
- 이미 처리한 날짜에 원본 행이 뒤늦게 생기면 넣지 않고 보고한다(사용자가 따로 요청할 때만 --late 로 같은 기준을 적용해 넣는다).
- 엑셀 수정은 XML을 직접 고쳐 드롭다운(데이터 유효성)과 서식을 그대로 둔다.

실제 출고 기준(--shipped <출고앱 기록 json> --cutover YYYY-MM-DD, 2026-12-02 출고분부터):
- 기준일 이후 출고일은 발주 줄이 아니라 출고앱(FL RELEASE)에서 작업자가 박스에 넣은 수량을 넣는다. 기준일 전 날짜는 건드리지 않는다.
- 출고를 끝낸(완료) 매장만 넣는다. 아직 박스를 안 넣은 매장(미입력)·박스에 없는 품목(미출고)·출고앱에 없는 발주(미등록)는 넣지 않고 보고한다.
- 늦게 입력된 출고는 다음 실행 때 원래 출고일로 넣는다. 한 번 넣은 출고(출고 기록 번호 + 품목)는 다시 넣지 않고, 뒤에 수량이 바뀌면 보고만 한다.
- 곱창이야기·두투미도 같은 방식(설정에 "sync" 필요). 두투미는 같은 날짜·같은 품목을 매장 합쳐 한 줄, 박스는 낱개로 환산.
- 두투미 특판(출고앱 매장명이 '특판'으로 시작, 2026-12-22 사용자 규칙)은 합치지 않고 매장마다 따로 한 줄, 비고 '특판 (매장명)'.
  '특판' 표시를 빠뜨린 매장은 두투미 배송현황 엑셀 거래처 표(--special)에 CJ특판으로 있으면 똑같이 특판으로 적고 알린다. 표에도 없는 새 매장은 알 수 없다.

설정 파일의 고객사 항목에 "sync" 가 있어야 대상이 된다:
    "sync": {"brands": [...], "tags": [...], "pk_as_box": false, "aliases": {"원본 품목": "엑셀 품목"}}
"""
import sys, os, re, json, zipfile, shutil, difflib, datetime as dt, collections, tempfile
from xml.sax.saxutils import escape
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_portal  # 재고 계산 재사용

# ---------------- 매칭 ----------------
def norm(s):
    s = str(s or '').lower()
    s = re.sub(r'\[[^\]]*\]', ' ', s)
    return re.sub(r'[\s()/·.,\-_~]', '', s)

def raw(s):
    return re.sub(r'[\s()\[\]/·.,\-_~]', '', str(s or '').lower())

MEAT = re.compile(r'(미국|호주|국내|캐나다|스페인|칠레|멕시코|뉴질랜드|브라질|아일랜드|덴마크|네덜란드)산|원물|슬라이스|포작업|분쇄육')

def branch(s):
    """점포명에서 지점명('부천점', '가산본점', '서초직영점')을 뽑는다. 없으면 ''."""
    m = re.findall(r'([가-힣A-Za-z0-9]+점)(?![가-힣])', re.sub(r'\([^)]*\)', ' ', str(s or '')))
    return re.sub(r'(본|직영|본사)점$', '점', m[-1].lower()) if m else ''    # '강동본점' = '강동점'

def same_branch(a, b):
    """지점명이 같으면 True. 한쪽에 지점명이 없거나, 띄어쓰기 없이 붙여 써서 한쪽이 다른 쪽 끝부분이면 같다고 본다."""
    return not a or not b or a.endswith(b) or b.endswith(a)

def sim(a, b):
    return difflib.SequenceMatcher(None, a, b).ratio()

class Client:
    def __init__(self, cid, brands, tags, items, stores, base_unit, per_box, aliases=None, pk_as_box=False, exclude=None, pack_items=None):
        self.cid, self.items, self.stores = cid, items, stores
        self.brands = [raw(b) for b in brands]
        self.item_tags = [raw(t) for t in tags]
        self.base_unit, self.per_box, self.pk_as_box = base_unit, per_box, pk_as_box
        self.pack_items = set(pack_items or [])                  # 박스 양식 안에서 팩으로 세는 품목(설정 "pack_items", 예: 삐삣버거 한우지방)
        self.aliases = {norm(k): v for k, v in (aliases or {}).items()}
        self.exclude = {norm(x) for x in (exclude or [])}        # 위탁재고가 아닌 원본 품목명(예: 정육)
        self.strip = sorted({norm(x) for x in brands + tags if norm(x)}, key=len, reverse=True)
        self.keys = {it: self._strip(norm(it)) for it in items}

    def _strip(self, k):
        for b in self.strip:
            if k.startswith(b) and len(k) > len(b): return k[len(b):]
        return k

    def who(self, brand, store, item):
        rb, rs, ri = raw(brand), raw(store), raw(item)
        if any(t and t in ri for t in self.item_tags): return 1.0, '품목 브랜드 표시'
        if any(b and (rb == b or rb.startswith(b)) for b in self.brands): return 1.0, '브랜드'
        if any(b and rs.startswith(b) for b in self.brands): return 0.95, '점포명'
        best = max((sim(rs, raw(s)) for s in self.stores), default=0)
        if best >= 0.85: return 0.85, '점포명 유사'
        return 0, ''

    def canon_store(self, store):
        """원본 점포명을 엑셀에 이미 있는 점포명으로 맞춘다(띄어쓰기·브랜드 표기 차이만). 지점명이 다르면 다른 매장이다
        (2026-11-26 '…든든한제육이 부천점'이 이름이 비슷하다고 '…든든한 제육이 길음점'으로 들어간 일이 있었다)."""
        rs = raw(store)
        for s in self.stores:
            if raw(s) == rs: return s, 1.0
        b = branch(store)
        ok = [s for s in self.stores if same_branch(b, branch(s))]
        best = max(ok, key=lambda s: sim(rs, raw(s)), default=None)
        if best and (sim(rs, raw(best)) >= 0.85 or (len(rs) >= 4 and raw(best).startswith(rs))):
            return best, sim(rs, raw(best))
        return str(store).strip(), 0.0

    def item(self, src):
        full = norm(src); n = self._strip(full)
        if full in self.exclude or n in self.exclude: return None, 0, '제외 품목'
        for key in (n, full):
            if key in self.aliases: return self.aliases[key], 1.0, '대응표'
        for it, k in self.keys.items():
            if n == k or full == norm(it): return it, 1.0, '일치'
        if MEAT.search(str(src)): return None, 0, '정육 상품'
        cands = [(it, k) for it, k in self.keys.items()
                 if k and any((k in x or x in k) and min(len(k), len(x)) >= 2 for x in (n, full))]
        if len(cands) == 1: return cands[0][0], 0.92, '포함'
        if cands: return max(cands, key=lambda c: len(c[1]))[0], 0.85, '포함(여러 후보)'
        if not self.keys: return None, 0, '없음'
        best = max(self.keys.items(), key=lambda kv: sim(n, kv[1]))
        sc = sim(n, best[1])
        if len(n) <= 3: sc = min(sc, 0.79)
        if sc >= 0.8: return best[0], sc, '비슷함'
        if sc >= 0.6: return best[0], sc, '약간 비슷'
        return None, sc, '없음'

    def qty(self, item, unit, q):
        u = str(unit or '').upper().strip(); per = self.per_box.get(item)
        base = 'PK' if item in self.pack_items else self.base_unit
        u = {'박스': 'BOX', 'BX': 'BOX', 'CTN': 'BOX', '팩': 'PK', '개': 'EA'}.get(u, u)      # 출고앱 발주는 단위를 한글로 적기도 한다
        if 'BOX' in u:
            if base == 'BOX': return q, None
            if per: return q * per, None
            return None, '박스입수 모름'
        if u in ('PK', 'EA'):
            if base != 'BOX': return q, None
            if self.pk_as_box: return q, None
            return None, '원본은 팩, 엑셀은 박스 단위'
        return None, f'단위 {unit} 처리 불가'

    def mixed_qty(self, item, parts, q):
        """한 매장이 같은 품목을 다른 단위로 나눠 발주한 것(1박스 + 1EA). 작업자 수량은 합쳐서 온다(2).
        발주 합계와 같으면 발주 줄마다 제 단위로 바꿔 더한다. 다르면 어느 단위가 바뀐 것인지 알 수 없다
        (2026-12-15 광양 오리간장소스: 1박스+1EA=6 인데 첫 줄 단위로만 계산해 10 이 들어간 일이 있었다)."""
        one = [self.qty(item, u, 1) for u, _ in parts]
        err = next((e for _, e in one if e), None)
        if err: return None, err
        if len({v for v, _ in one}) == 1: return self.qty(item, parts[0][0], q)       # 단위 이름만 다르고 환산이 같다
        if abs(q - sum(n for _, n in parts)) < 1e-9: return sum(v * n for (v, _), (_, n) in zip(one, parts)), None
        return None, f"발주가 {' + '.join(f'{n:g}{u}' for u, n in parts)} 로 섞여 있는데 출고 수량({q:g})이 달라 낱개로 바꿀 수 없음"


def classify(rows, clients):
    out = []
    for r in rows:
        d, _, brand, store, item, unit, q = r[:7]
        sid = r[7] if len(r) > 7 else None
        parts, solo = r[8:10] if len(r) > 9 else (None, 0)
        cands = []
        for c in clients:
            w, why = c.who(brand, store, item)
            if w == 0: continue
            it, isc, iwhy = c.item(item)
            cands.append((c, w, why, it, isc, iwhy))
        if not cands: continue
        cands.sort(key=lambda x: (x[3] is not None and x[4] >= 0.8, x[1] * x[4]), reverse=True)
        c, w, why, it, isc, iwhy = cands[0]
        if it is None: continue                       # 위탁재고 품목이 아님(정육 등)
        qv, qerr = c.mixed_qty(it, parts, q) if parts else c.qty(it, unit, q)
        if isc >= 0.9 and w >= 0.95 and qerr is None: lvl = '자동'
        elif isc >= 0.8 and w >= 0.85 and qerr is None: lvl = '추정'
        elif isc < 0.6: continue
        else: lvl = '보류'
        cs, ssc = c.canon_store(store)
        if lvl == '자동' and ssc < 1.0 and w < 1.0: lvl = '추정'
        out.append({'고객사': c.cid, '일자': d, '점포': cs, '원본점포': store, '원본브랜드': brand, '원본품목': item,
                    '품목': it, '원본단위': unit, '원본수량': q, '수량': qv, '판정': lvl, '출고id': sid, '단독박스': solo,
                    '근거': f'{why} / {iwhy}({isc:.2f})' + (f' / {qerr}' if qerr else '')})
    return out

# ---------------- 엑셀 읽기 ----------------
# 양식별 출고내역 열: 열 번호(1부터)
LAYOUT = {
    'standard':  {'date': 1, 'brand': 2, 'store': 3, 'item': 4, 'unit': 5, 'qty': 6, 'base': 'BOX'},
    'pack6':     {'date': 1, 'brand': 2, 'store': 3, 'item': 4, 'unit': 5, 'qty': 6, 'base': 'PK'},
    'pack_info': {'date': 1, 'store': 2, 'item': 3, 'unit': 4, 'qty': 5, 'base': 'PK'},
    'pack_ledger': {'date': 1, 'kind': 2, 'store': 3, 'item': 4, 'unit': 5, 'qty': 6, 'base': 'PK', 'sheet': '수불내역'},   # 입고·출고·조정을 한 시트에 쓰는 양식
    'brand_pack': {'date': 1, 'store': 2, 'item': 3, 'box': 4, 'qty': 5, 'base': 'PK'},
    'box_ledger': {'date': 1, 'kind': 2, 'store': 3, 'item': 4, 'unit': 5, 'qty': 6, 'base': 'BOX', 'sheet': '수불내역'},   # 표준(박스) 양식을 한 시트로 합친 것
    'store_first': {'date': 1, 'store': 2, 'item': 3, 'unit': 4, 'qty': 5, 'base': 'BOX'},
    'single_ledger': {'date': 1, 'kind': 2, 'item': 4, 'qty': 5, 'memo': 6, 'base': 'EA', 'sheet': '수불내역'},   # 두투미: 매장 열 없이 날짜·품목마다 한 줄, 수량은 낱개. 특판은 따로 한 줄 + 비고
}

_LEDGER = {}
def layout_for(cfg, path=None):
    """양식별 열. 입고내역·출고내역을 '수불내역' 한 시트로 합친 파일(2026-12-11 전환)은 kind 와 상관없이 수불내역 열로 읽고 쓴다."""
    kind = cfg['kind']
    if kind in ('standard', 'pack6', 'brand_pack', 'store_first'):
        k = cfg.get('id') or cfg.get('file')
        if path:
            with zipfile.ZipFile(path) as z: _LEDGER[k] = 'name="수불내역"' in z.read('xl/workbook.xml').decode('utf-8')
        if _LEDGER.get(k): return dict(LAYOUT['box_ledger'], base=LAYOUT[kind]['base'])
    return LAYOUT[kind]

def to_int(v):
    m = re.search(r'\d+', str(v or ''))
    return int(m.group()) if m else None

def read_client(cfg, path):
    wb = openpyxl.load_workbook(path, data_only=True)
    kind, L = cfg['kind'], layout_for(cfg, path)
    per, items = {}, []
    if kind in ('pack_info', 'pack_ledger'):
        pi = wb['품목정보']
        for r in range(5, pi.max_row + 1):
            n = pi.cell(r, 3).value
            if n: per[str(n).strip()] = to_int(pi.cell(r, 7).value)
        items = list(per)
    elif kind == 'brand_pack':
        pi = wb['품목정보']
        for r in range(6, pi.max_row + 1):
            n = pi.cell(r, 4).value
            if not n or n == '매장명': break
            per[str(n).strip()] = to_int(pi.cell(r, 6).value)
        items = list(per)
    elif kind == 'single_ledger':
        st = wb['입출고현황']
        for r in range(6, st.max_row + 1):
            n = st.cell(r, 3).value
            if not n: continue
            if str(n).strip() == '합계': break
            v = st.cell(r, 4).value
            per[str(n).strip()] = int(v) if isinstance(v, (int, float)) and v else None
        items = list(per)
    elif kind == 'pack6':
        pi = wb['품목정보']
        for r in range(5, pi.max_row + 1):
            n = pi.cell(r, 3).value
            if n: per[str(n).strip()] = to_int(pi.cell(r, 5).value) or 6
        items = list(per)
    else:
        st = wb['입출고현황']
        for r in range(8, st.max_row + 1):
            n = st.cell(r, 2).value
            if not n or n == '합계': break
            if n != '소계': items.append(str(n).strip())
    ws = wb[L.get('sheet', '출고내역')]
    ledger, last_row = [], 1
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, L['date']).value
        if v is None: continue
        last_row = r
        if not isinstance(v, dt.datetime): continue
        if 'kind' in L and str(ws.cell(r, L['kind']).value or '').strip() != '출고': continue
        g = lambda k: ws.cell(r, L[k]).value if k in L else None
        ledger.append({'일자': v.date(), '점포': str(g('store') or '').strip(), '품목': str(g('item') or '').strip(),
                       '수량': g('qty'), '브랜드': str(g('brand') or '').strip(), '단위': str(g('unit') or '').strip(),
                       '비고': str(g('memo') or '').strip()})
    return items, per, ledger, last_row

# ---------------- 엑셀 쓰기 (XML) ----------------
def col_letter(c):
    s = ''
    while c: c, m = divmod(c - 1, 26); s = chr(65 + m) + s
    return s

def col_num(letters):
    n = 0
    for ch in letters: n = n * 26 + ord(ch) - 64
    return n

def sheet_path(z, name):
    wbx = z.read('xl/workbook.xml').decode('utf-8')
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wbx).group(1)
    rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    tgt = re.search(r'<Relationship [^>]*Id="%s"[^>]*Target="([^"]+)"' % rid, rels) or \
          re.search(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
    t = tgt.group(1)
    return t.lstrip('/') if t.startswith('/') else 'xl/' + t

ROW_RE = re.compile(r'<row [^>]*?r="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.S)
CELL_RE = re.compile(r'<c [^>]*?r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)

def cell_xml(ref, style, value=None, formula=None):
    s = f' s="{style}"' if style is not None else ''
    if formula is not None:
        v = f'<v>{value}</v>' if value is not None else ''
        return f'<c r="{ref}"{s}><f>{escape(formula)}</f>{v}</c>'
    if value is None or value == '':
        return f'<c r="{ref}"{s}/>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{value:g}</v></c>' if isinstance(value, float) else f'<c r="{ref}"{s}><v>{value}</v></c>'
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>'

def append_rows(path, out_path, sheet, start_row, new_rows):
    """new_rows: [{col번호: 값 또는 ('=f', 계산값)}] → start_row 부터 차례로 기록."""
    zin = zipfile.ZipFile(path)
    sp = sheet_path(zin, sheet)
    x = zin.read(sp).decode('utf-8')
    sd_start = x.index('<sheetData'); sd_end = x.index('</sheetData>')
    head, body, tail = x[:sd_start], x[sd_start:sd_end], x[sd_end:]
    rows = {int(m.group(1)): m.group(0) for m in ROW_RE.finditer(body)}
    # 서식 견본: 시작행 바로 윗줄(없으면 2행)
    tpl_row = rows.get(start_row - 1) or rows.get(2) or ''
    tpl = {col_num(m.group(1)): m.group(0) for m in CELL_RE.finditer(tpl_row)}
    tpl_rn = int(re.match(r'<row [^>]*?r="(\d+)"', tpl_row).group(1)) if tpl_row else None      # 견본 줄 번호(수식의 줄 번호를 바꿀 때 쓴다)
    empty = lambda cx: not re.search(r'<v>|<is>|<f>', cx or '')
    def style_of(cxml):
        m = re.search(r'\ss="(\d+)"', cxml or '')
        return m.group(1) if m else None
    for i, vals in enumerate(new_rows):
        rn = start_row + i
        old = rows.get(rn)
        cells = {}
        if old:
            for m in CELL_RE.finditer(old): cells[col_num(m.group(1))] = m.group(0)
            for c, cx in cells.items():                       # 기존 값이 있으면 덮어쓰지 않도록 확인
                if c in vals and re.search(r'<v>|<is>', cx) and '<f>' not in cx:
                    raise RuntimeError(f'{sheet} {rn}행 {col_letter(c)}열에 이미 값이 있어 중단')
        for c in set(tpl) | set(vals):
            ref = f'{col_letter(c)}{rn}'
            base = (tpl.get(c) if c in vals else None) or cells.get(c) or tpl.get(c)     # 값을 쓰는 칸은 윗줄(견본) 서식 — 미리 만들어 둔 빈 줄의 서식이 달라도 날짜·숫자 모양이 같게
            st = style_of(base)
            f_old = re.search(r'<f>(.*?)</f>', cells.get(c) or '', re.S)
            if c in vals:
                v = vals[c]
                if isinstance(v, tuple):                       # (수식, 계산값)
                    cells[c] = cell_xml(ref, st, v[1], v[0])
                else:
                    cells[c] = cell_xml(ref, st, v)
            elif c not in cells or empty(cells[c]):
                f_tpl = re.search(r'<f>(.*?)</f>', tpl.get(c) or '', re.S)
                if f_tpl and tpl_rn:                            # 견본 줄 수식을 줄 번호만 바꿔 복사(미리 만들어 둔 빈 칸에도)
                    from xml.sax.saxutils import unescape
                    f = re.sub(r'(?<![A-Z$])([A-Z]{1,2})%d(?!\d)' % tpl_rn, lambda m: m.group(1) + str(rn), unescape(f_tpl.group(1)))
                    cells[c] = cell_xml(ref, style_of(tpl.get(c)) or st, None, f)
                elif c not in cells:
                    cells[c] = cell_xml(ref, st)
            elif f_old and c not in vals:
                pass
        attrs = ''
        if old:
            attrs = re.match(r'<row ([^>]*?)/?>', old).group(1)
            attrs = re.sub(r'\s*spans="[^"]*"', '', attrs)
        else:
            m = re.match(r'<row ([^>]*?)/?>', tpl_row)
            attrs = re.sub(r'\s*spans="[^"]*"', '', m.group(1)) if m else f'r="{rn}"'
            attrs = re.sub(r'r="\d+"', f'r="{rn}"', attrs)
        rows[rn] = f'<row {attrs}>' + ''.join(cells[c] for c in sorted(cells)) + '</row>'
    new_body = '<sheetData>' + ''.join(rows[k] for k in sorted(rows))
    x2 = head + new_body + tail
    last = max(rows)
    x2 = re.sub(r'<dimension ref="([A-Z]+\d+):([A-Z]+)(\d+)"/>',
                lambda m: f'<dimension ref="{m.group(1)}:{m.group(2)}{max(int(m.group(3)), last)}"/>', x2, count=1)
    tmp = out_path + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == sp: data = x2.encode('utf-8')
            elif info.filename == 'xl/workbook.xml':
                w = data.decode('utf-8')
                if '<calcPr' in w:
                    w = re.sub(r'<calcPr([^>]*?)\s*fullCalcOnLoad="[^"]*"', r'<calcPr\1', w)
                    w = w.replace('<calcPr', '<calcPr fullCalcOnLoad="1"', 1)
                else:
                    w = w.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>')
                data = w.encode('utf-8')
            zout.writestr(info, data)
    zin.close()
    os.replace(tmp, out_path)

# ---------------- 실행 ----------------
def excel_serial(d):
    return (d - dt.date(1899, 12, 30)).days

def key(d, store, item, q):
    return f'{d.isoformat()}|{raw(store)}|{item}|{float(q or 0):g}'

def load_source(path):
    """원본 행 (date, 권역, 브랜드, 점포명, 품목, 규격, 수량). .json 이면 발주 누적 테이블, 아니면 통합 구글 시트를 내려받은 xlsx."""
    if str(path).lower().endswith('.json'):
        import orders_table
        return orders_table.source_rows(path)
    return load_xlsx_source(path)

def load_xlsx_source(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb['통합출고내역']
    rows = []
    for r in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        if isinstance(r[0], dt.datetime) and r[4] and isinstance(r[6], (int, float)) and r[6] > 0:
            rows.append((r[0].date(),) + tuple(r[1:7]))
    return rows

OWN_CLIENTS = {'직배송': '수도권', '배송대행': '지방권'}       # 출고앱 구분 → 권역. 그 밖(두투미·곱창이야기)은 위탁: 브랜드 = 구분 이름
BOX_UNIT = re.compile(r'^(박스|box|bx|ctn)$', re.I)


def skey(m):
    """한 번 넣은 출고를 다시 넣지 않기 위한 열쇠: 출고 기록 번호 + 수불 품목(수량이 바뀌어도 같은 열쇠)."""
    return f"{m['일자'].isoformat()}|#{m['출고id']}|{m['품목']}"


def store_key(x):
    return raw(re.sub(r'\([^)]*\)', '', str(x or '')))


def split_special(store):
    """출고앱 매장명 앞머리의 '특판' → (특판인지, '특판'을 뗀 매장명). fl-release src/lib/dutumiExcel.ts 의 splitSpecial 과 같은 규칙."""
    t = str(store or '').strip()
    m = re.match(r'[\[(]?\s*(?:CJ\s*)?특판\s*[\])]?[\s\-_:·/]*(.*)$', t, re.I)
    if not m: return False, t
    return True, re.sub(r'^\(([^()]*)\)$', r'\1', m.group(1).strip()).strip() or t


def store_norm(x):
    return re.sub(r'점$', '', re.sub(r'[\s()·.]', '', str(x or ''))).lower()


def load_store_types(path):
    """두투미 배송현황 엑셀 '전체' 시트 거래처 표(N 출고유형 · O 거래처) → {거래처: {출고유형}}."""
    wb = openpyxl.load_workbook(build_portal.readable(path), data_only=True, read_only=True)
    out = {}
    for ty, name in wb['전체'].iter_rows(min_col=14, max_col=15, values_only=True):
        if ty and name: out.setdefault(str(name).strip(), set()).add(str(ty).strip())
    wb.close()
    if not any('CJ특판' in v for v in out.values()): raise RuntimeError('거래처 표에서 CJ특판 매장을 찾지 못함')
    return out


def special_store(store, types):
    """거래처 표에서 CJ특판으로만 잡히는 매장이면 그 거래처명, 아니면 ''. 이름 맞추기는 fl-release matchStore 와 같다(같은 이름 → 일부 일치, 지점과도 겹치면 지점)."""
    n = store_norm(store)
    hit = [k for k in types if store_norm(k) == n]
    if not hit and len(n) >= 2: hit = [k for k in types if len(store_norm(k)) >= 2 and (store_norm(k) in n or n in store_norm(k))]
    return hit[0] if hit and all(types[k] == {'CJ특판'} for k in hit) else ''


def load_shipped(path, cutover, today):
    """출고앱 기록(/api/export) → (나간 줄, 미입력 줄, 미출고 줄, 출고앱에 있는 (날짜, 매장, 품목)).
    줄 = (date, 권역, 브랜드, 매장, 품목, 단위, 수량, 출고 기록 번호, 단위가 섞인 발주 줄 [(단위, 수량)] 또는 None, 그 품목만 담은 박스 수). 나간 수량은 박스(0박스 칸 제외)에 적힌 품목별 수량."""
    import daily_source
    ships = json.load(open(path, encoding='utf-8'))
    ships = ships.get('shipments', ships) if isinstance(ships, dict) else ships
    out, pend, miss, known = [], [], [], set()
    for sh in ships:
        d = dt.date.fromisoformat(str(sh.get('ship_date'))[:10])
        if d < cutover or d > today: continue
        client, store = sh.get('client') or '', str(sh.get('store_name') or '').strip()
        zone = OWN_CLIENTS.get(client, '위탁')
        brand = daily_source.brand_of(store) if client in OWN_CLIENTS else client
        want, unit, parts = collections.OrderedDict(), {}, {}
        for l in sh.get('lines') or []:
            it = str(l.get('item') or '').strip()
            if not it: continue
            want[it] = want.get(it, 0) + (l.get('quantity') or 0)
            unit.setdefault(it, str(l.get('unit') or ''))
            parts.setdefault(it, []).append((str(l.get('unit') or '').strip(), l.get('quantity') or 0))
        parts = {it: p for it, p in parts.items() if len({u for u, _ in p}) > 1}      # 같은 품목을 다른 단위로 나눠 발주한 것만
        for it, p in parts.items(): unit[it] = '+'.join(dict.fromkeys(u for u, _ in p))
        got = collections.Counter(); boxed = set(); solo = collections.Counter()
        for b in sh.get('boxes') or []:
            if (b.get('count') or 0) <= 0: continue
            its = b.get('items') or []
            for it in its:
                q = (b.get('qty') or {}).get(it)
                if q is None:                         # 예전 기록: 박스 단위 품목 하나짜리 칸은 박스 수, 그 밖은 발주 수량 전부
                    q = b.get('count') if len(its) == 1 and BOX_UNIT.match(unit.get(it, '').strip()) else want.get(it, 0)
                got[it] += q or 0; boxed.add(it)
                if len(its) == 1: solo[it] += b.get('count') or 0
        for it, w in want.items():
            known.add((d, store_key(store), raw(it)))
            row = lambda q: (d, zone, brand, store, it, unit[it], float(q), sh.get('id'), parts.get(it), solo[it])
            if not sh.get('completed_at'):
                pend.append(row(w)); continue
            if it in boxed and got[it] > 0: out.append(row(got[it]))
            lack = round(w - got[it], 3)
            if lack > 0: miss.append(row(lack))
    return out, pend, miss, known


def run(base_dir, cfg_file, src_file, state_file, apply=False, today=None, files=None, enter_late=None, shipped=None, cutover=None, store_types=None):
    today = today or dt.date.today()
    enter_late = bool(enter_late)   # 기본은 넣지 않는다: 이미 처리한 날짜에 늦게 추가된 주문은 보고만 한다(--late 를 줄 때만 넣는다)
    clients_cfg = [c for c in json.load(open(cfg_file, encoding='utf-8')) if c.get('sync')]
    state = json.load(open(state_file, encoding='utf-8')) if os.path.exists(state_file) else {}
    src = [r for r in load_source(src_file) if r[0] <= today]
    src_max = max(r[0] for r in src)
    ship_mode = bool(shipped and cutover)
    if ship_mode:                                    # 기준일 이후는 출고앱 기록이 원본. 발주 줄은 '출고앱에 없는 발주' 보고에만 쓴다
        ship_rows, pend_rows, miss_rows, known = load_shipped(shipped, cutover, today)
        orders = [r for r in src if r[0] >= cutover and (r[0], store_key(r[3]), raw(r[4])) not in known]
        src = ship_rows
        src_max = max([r[0] for r in ship_rows + pend_rows] + [cutover - dt.timedelta(days=1)])
    prepared = []
    for cfg in clients_cfg:
        path = (files or {}).get(cfg['id']) or os.path.join(base_dir, cfg['file'])
        items, per, ledger, last_row = read_client(cfg, path)
        sy = cfg['sync']; L = layout_for(cfg)
        if sy.get('shipped_only') and not (shipped and cutover): continue     # 출고앱 기록으로만 넣는 고객사(곱창이야기·두투미)
        stores = sorted({x['점포'] for x in ledger if x['점포']})
        cl = Client(cfg['id'], sy.get('brands', []), sy.get('tags', []), items, stores, L['base'], per,
                    sy.get('aliases'), sy.get('pk_as_box', False), sy.get('exclude'), cfg.get('pack_items'))
        prepared.append((cfg, path, cl, ledger, last_row, per))
    matched = classify(src, [p[2] for p in prepared])
    extra = {k: classify(v, [p[2] for p in prepared]) for k, v in (('미입력', pend_rows), ('미출고', miss_rows), ('미등록', orders))} if ship_mode else {}
    report, plans = {}, {}
    for cfg, path, cl, ledger, last_row, per in prepared:
        cid = cfg['id']; L = layout_for(cfg); sy = cfg['sync']
        mine = [m for m in matched if m['고객사'] == cid]
        st = state.get(cid)
        if not st and ship_mode:                     # 실제 출고 기준으로 처음 넣는 고객사: 기준일 전날까지 처리한 것으로 본다
            st = {'처리일': (cutover - dt.timedelta(days=1)).isoformat(), '확인한원본': []}
        if not st:                                   # 처음: 엑셀 마지막 날짜까지 처리한 것으로 본다
            wm = max([x['일자'] for x in ledger], default=dt.date.fromisoformat(cfg['start']) - dt.timedelta(days=1))
            st = {'처리일': wm.isoformat(), '확인한원본': sorted({key(m['일자'], m['원본점포'], m['원본품목'], m['원본수량']) for m in mine if m['일자'] <= wm})}
        wm = dt.date.fromisoformat(st['처리일'])
        seen = set(st['확인한원본'])
        late = [m for m in mine if m['일자'] <= wm and key(m['일자'], m['원본점포'], m['원본품목'], m['원본수량']) not in seen]
        new = sorted([m for m in mine if m['일자'] > wm], key=lambda m: (m['일자'], m['점포']))
        changed, sent = [], dict(st.get('출고수량') or {})
        if ship_mode:                                # 아직 안 넣은 출고는 날짜와 상관없이 후보(늦게 입력된 출고 포함)
            for m in mine:
                k = skey(m)
                if k in seen and k in sent and abs(sent[k] - (m['수량'] or 0)) > 1e-9:
                    m['전수량'] = sent[k]; changed.append(m); sent[k] = m['수량'] or 0
            late = []
            new = sorted([m for m in mine if skey(m) not in seen], key=lambda m: (m['일자'], m['점포']))
            for m in new:
                if m['일자'] <= wm: m['늦음'] = True
        # 발주는 낱개인데 한 박스 분량도 안 되는 수량이 박스 여러 개로 나갔으면 실제로는 박스 출고일 수 있다 — 넣기는 그대로 넣고 알린다
        # (2026-12-21 동탄아울렛 육개장 2EA 가 박스 2개 → 실제는 2박스 36개였다)
        boxy = [m for m in new if ship_mode and L['base'] != 'BOX' and '+' not in str(m['원본단위']) and not BOX_UNIT.match(str(m['원본단위'] or '').strip())
                and (m.get('단독박스') or 0) >= 2 and (per.get(m['품목']) or 0) > (m['수량'] or 0)]
        unmarked = []
        if 'store' not in L and ship_mode:           # 매장 열이 없는 양식(두투미): 자동 판정 줄을 날짜·품목마다 한 줄로 합친다
            merged, rest = collections.OrderedDict(), []
            for m in new:
                if m['판정'] != '자동' or m['수량'] is None: rest.append(m); continue
                sp, name = split_special(m['원본점포'])
                if not sp and special_store(name, store_types or {}):       # '특판' 표시를 빠뜨렸지만 배송현황 거래처 표에 CJ특판으로 있는 매장
                    sp = True; unmarked.append(dict(m, 표이름=special_store(name, store_types)))
                # 특판은 일반 출고와 합치지 않고 매장마다 한 줄, 비고에 '특판 (매장명)'
                memo = (f'특판 ({name})' if not split_special(name)[0] else '특판') if sp else ''
                g = merged.setdefault((m['일자'], m['품목'], memo), dict(m, 점포='', 수량=0, 묶음=[], 늦음=False, 비고=memo))
                g['수량'] += m['수량']; g['묶음'].append(m); g['늦음'] = g['늦음'] or bool(m.get('늦음'))
            new = rest + sorted(merged.values(), key=lambda g: (g['일자'], bool(g['비고'])))       # 같은 날짜에서는 일반 출고 다음에 특판
        if enter_late and not ship_mode:             # 이미 처리한 날짜에 뒤늦게 생긴 원본 행도 같은 기준(자동 판정·재고·이미 있음)으로 넣는다
            for m in late: m['늦음'] = True
            new = sorted(late, key=lambda m: (m['일자'], m['점포'])) + new
            late = []
        have = collections.Counter(key(x['일자'], x['점포'], x['품목'], x['수량']) for x in ledger)
        # 특판 줄은 엑셀의 특판 줄(비고에 '특판')하고만 견준다 — 수량이 같은 일반 출고를 보고 '이미 있음'으로 빠뜨리지 않게. 특판부터 짝을 지운다
        have_sp = collections.Counter(key(x['일자'], x['점포'], x['품목'], x['수량']) for x in ledger if '특판' in x['비고'])
        for m in new:
            if not m.get('비고'): continue
            k = key(m['일자'], m['점포'], m['품목'], m['수량'] or 0)
            if have_sp.get(k): have_sp[k] -= 1; have[k] -= 1; m['처리'] = '이미 있음'
        # 현재고
        _, stock, _ = build_portal.build(dict(cfg, file=path), '')
        cur = {s['품목']: s['수량'] for s in stock}
        brand_of = collections.Counter((x['점포'], x['브랜드']) for x in ledger if x['브랜드'])
        unit_of = collections.Counter((x['품목'], x['단위']) for x in ledger if x['단위'])
        unit_any = collections.Counter(x['단위'] for x in ledger if x['단위'])
        add, hold = [], []
        for m in new:
            if m.get('처리') == '이미 있음': continue
            k = key(m['일자'], m['점포'], m['품목'], m['수량'] or 0)
            if have.get(k) and not m.get('비고'):
                have[k] -= 1; m['처리'] = '이미 있음'; continue
            if m['판정'] != '자동':
                m['처리'] = f"보류({m['판정']}): {m['근거']}"; hold.append(m); continue
            q = m['수량']
            if cfg['kind'] == 'brand_pack':
                p = per.get(m['품목'])
                if not p or q % p:
                    m['처리'] = '보류: 박스로 나누어떨어지지 않음'; hold.append(m); continue
            left = cur.get(m['품목'], 0) - q
            if left < 0:
                m['처리'] = f"보류: 재고 부족 (현재고 {cur.get(m['품목'], 0):g}, 출고 {q:g})"; hold.append(m); continue
            cur[m['품목']] = left
            m['처리'] = '입력'; add.append(m)
        rows = []
        for m in add:
            v = {L['date']: excel_serial(m['일자']), L['item']: m['품목']}
            if 'store' in L: v[L['store']] = m['점포']
            if 'kind' in L: v[L['kind']] = '출고'
            if m.get('비고') and 'memo' in L: v[L['memo']] = m['비고']
            if 'brand' in L:
                b = [bb for (s, bb), _ in brand_of.most_common() if s == m['점포']]
                v[L['brand']] = b[0] if b else (m['점포'] if m['점포'] in (sy.get('brand_same_as_store') or []) else (m['원본브랜드'] or ''))
            if 'unit' in L:
                u = [uu for (it, uu), _ in unit_of.most_common() if it == m['품목']]
                v[L['unit']] = u[0] if u else (unit_any.most_common(1)[0][0] if unit_any else m['원본단위'])
            if cfg['kind'] == 'brand_pack' and 'box' not in L:   # 한 시트: 수량 칸에 =입수*박스
                v[L['qty']] = (f"{per[m['품목']]}*{int(m['수량'] // per[m['품목']])}", m['수량'])
            elif cfg['kind'] == 'brand_pack':
                v[L['box']] = int(m['수량'] // per[m['품목']])
                v[L['qty']] = ('IF(OR(C{r}="",D{r}=""),"",D{r}*VLOOKUP(C{r},품목정보!$D:$F,3,FALSE))', m['수량'])
            else:
                v[L['qty']] = m['수량']
            rows.append(v)
        plans[cid] = (path, last_row + 1, rows)
        new_wm = max(wm, src_max)
        if ship_mode:                                # 이번에 본 출고(입력·이미 있음·보류)는 다시 보지 않는다. 미입력 매장은 열쇠를 남기지 않아 다음에 다시 본다
            for m in new:
                for x in m.get('묶음') or [m]:
                    seen.add(skey(x)); sent[skey(x)] = x['수량'] or 0
        else:
            seen |= {key(m['일자'], m['원본점포'], m['원본품목'], m['원본수량']) for m in mine if m['일자'] <= new_wm}
        report[cid] = {'처리일(전)': wm.isoformat(), '처리일(후)': new_wm.isoformat(), '마지막엑셀행': last_row,
                       '입력': add, '보류': hold, '이미있음': [m for m in new if m.get('처리') == '이미 있음'], '늦게들어온원본': late,
                       '수량바뀜': changed, '특판표시없음': unmarked, '박스의심': [dict(m, 입수=per[m['품목']]) for m in boxy], **{k: [m for m in v if m['고객사'] == cid] for k, v in extra.items()}}
        state[cid] = {'처리일': new_wm.isoformat(), '확인한원본': sorted(seen)}
        if ship_mode: state[cid]['출고수량'] = sent
    if apply:
        for cid, (path, start, rows) in plans.items():
            if not rows: continue
            fixed = []
            for i, v in enumerate(rows):
                r = start + i
                fixed.append({c: ((val[0].replace('{r}', str(r)), val[1]) if isinstance(val, tuple) else val) for c, val in v.items()})
            append_rows(path, path, layout_for(next(c for c in clients_cfg if c['id'] == cid)).get('sheet', '출고내역'), start, fixed)
        json.dump(state, open(state_file, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    return report, src_max

def fmt(report, src_max, applied, cutover=None):
    out = [f'원본 마지막 날짜: {src_max}  ({"엑셀에 입력함" if applied else "미리보기 - 엑셀은 그대로"})' + (f'  [실제 출고 기준: 출고일 {cutover} 부터]' if cutover else '')]
    for cid, r in report.items():
        out.append(f"\n[{cid}] {r['처리일(전)']} 다음 날부터 → 입력 {len(r['입력'])}건 / 보류 {len(r['보류'])}건 / 이미 있음 {len(r['이미있음'])}건 / 늦게 들어온 원본 {len(r['늦게들어온원본'])}건")
        late_tag = lambda m: '  ← 늦게 들어온 주문' if m.get('늦음') else ''
        for m in r['입력']: out.append(f"  + {m['일자']} {m['점포']} | {m['품목']} {m['수량']:g}{'  [비고: ' + m['비고'] + ']' if m.get('비고') else ''}{late_tag(m)}")
        for m in r['보류']: out.append(f"  ? {m['일자']} {m['원본점포']} | {m['원본품목']} {m['원본단위']} {m['원본수량']:g} → {m['품목']} | {m['처리']}{late_tag(m)}")
        for m in r['늦게들어온원본']: out.append(f"  ! 늦게: {m['일자']} {m['원본점포']} | {m['원본품목']} {m['원본단위']} {m['원본수량']:g}")
        line = lambda m: f"{m['일자']} {m['원본점포']} | {m['원본품목']} {m['원본단위']} {m['원본수량']:g}"
        for m in r.get('미입력') or []: out.append('  - 미입력(박스 입력 전이라 넣지 않음): ' + line(m))
        for m in r.get('미출고') or []: out.append('  - 미출고(박스에 없어 넣지 않음): ' + line(m))
        for m in r.get('미등록') or []: out.append('  - 미등록(출고앱에 없는 발주라 넣지 않음): ' + line(m))
        for m in r.get('수량바뀜') or []: out.append(f"  * 출고 수량이 바뀜(엑셀은 그대로, 직접 고쳐야 함): {m['일자']} {m['원본점포']} | {m['품목']} {m['전수량']:g} → {m['수량']:g}")
        for d, st, nm in dict.fromkeys((m['일자'], m['원본점포'], m['표이름']) for m in r.get('특판표시없음') or []):
            out.append(f"  # '특판' 표시 없이 등록됨(배송현황 표에 CJ특판이라 특판으로 적음): {d} {st}" + (f" = 표의 '{nm}'" if store_norm(nm) != store_norm(st) else ''))
        for m in r.get('박스의심') or []: out.append(f"  % 박스 출고인지 확인(엑셀에는 {m['수량']:g} 으로 계산): {line(m)} 인데 박스 {m['단독박스']:g}개로 나감 (1박스 {m['입수']:g}개, 박스 출고면 {m['단독박스'] * m['입수']:g})")
    return '\n'.join(out)

if __name__ == '__main__':
    a = sys.argv[1:]
    apply = '--apply' in a
    today = None
    if '--today' in a: today = dt.date.fromisoformat(a[a.index('--today') + 1])
    opt = lambda n: a[a.index(n) + 1] if n in a else None
    pos = [x for i, x in enumerate(a) if not x.startswith('--') and (i == 0 or a[i - 1] not in ('--today', '--shipped', '--cutover', '--special'))]
    late = '--late' in a
    cut = dt.date.fromisoformat(opt('--cutover')) if opt('--cutover') else None
    types = None
    if opt('--special'):
        try: types = load_store_types(opt('--special'))
        except Exception as e: print(f"[특판 대조] 두투미 배송현황 거래처 표를 읽지 못함({e}) - '특판' 표시가 있는 매장만 따로 적음")
    rep, mx = run(pos[0], pos[1], pos[2], pos[3], apply, today, enter_late=late, shipped=opt('--shipped'), cutover=cut, store_types=types)
    print(fmt(rep, mx, apply, cut if opt('--shipped') else None))
