"""날짜별 발주 파일(GSFM_발주정리시트_YYMMDD) → 통합 출고내역과 같은 모양의 행.

통합 구글 시트(GSFM_출고내역통합_자동화)의 '통합출고내역'과 같은 규칙으로 만든다
(통합 시트의 실제 데이터와 날짜별 파일을 대조해 확인한 규칙):
- 읽는 시트: 직배송(냉장) · 오전배송1차(냉장냉동) · 배송대행 · 지방용차출고건  (미출고 건·CS전달내역 등은 읽지 않는다)
- 출고일자: 파일 이름의 YYMMDD (시트 위쪽 날짜 칸은 전날 것이 남아 있는 일이 있어 쓰지 않는다. 이름에 날짜가 없을 때만 쓴다)
- 권역: 직배송·오전배송1차 = 수도권 / 배송대행·지방용차출고건 = 지방권
- 브랜드: 점포명의 첫 단어(띄어쓰기 앞). 띄어쓰기가 없으면 점포명 전체
- 품목·수량이 있는 줄만 (수량은 0보다 큰 숫자)

사용법:
    python tools/daily_source.py <날짜별 xlsx> [<날짜별 xlsx> ...]        → 읽은 행 수를 시트별로 출력
"""
import sys, os, re, datetime as dt
import openpyxl

SHEETS = (('직배송(냉장)', '수도권'), ('오전배송1차(냉장냉동)', '수도권'), ('배송대행', '지방권'), ('지방용차출고건', '지방권'))


def _key(name):
    return re.sub(r'\s', '', str(name or ''))


def brand_of(store):
    s = str(store or '').strip()
    return s.split()[0] if s else ''


def file_date(path):
    m = re.search(r'(\d{2})(\d{2})(\d{2})(?!\d)', os.path.basename(path))
    if not m: return None
    try: return dt.date(2000 + int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError: return None


def read_daily(path):
    """[(출고일자 date, 권역, 브랜드, 점포명, 품목, 규격, 수량, 시트이름)] 을 돌려준다."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    by_key = {_key(n): n for n in wb.sheetnames}
    fallback = file_date(path)
    out = []
    for want, region in SHEETS:
        name = by_key.get(_key(want))
        if not name: continue
        day, cols = None, None
        for r in wb[name].iter_rows(values_only=True):
            r = list(r[:20])
            if day is None and cols is None:
                d = next((c for c in r if isinstance(c, dt.datetime)), None)
                if d: day = d.date()
            txt = [str(c).strip() if isinstance(c, str) else None for c in r]
            if '품목' in txt and '수량' in txt:                 # 머리글 줄(한 시트에 표가 둘이면 다시 나온다)
                ci = txt.index('품목')
                cols = {'store': txt.index('매장명') if '매장명' in txt else ci - 1, 'item': ci,
                        'unit': txt.index('규격') if '규격' in txt else ci + 1, 'qty': txt.index('수량')}
                continue
            if not cols: continue
            g = lambda k: r[cols[k]] if 0 <= cols[k] < len(r) else None
            store, item, q = g('store'), g('item'), g('qty')
            if not (isinstance(store, str) and store.strip() and item is not None and str(item).strip()): continue
            if isinstance(q, bool) or not isinstance(q, (int, float)) or q <= 0: continue
            unit = g('unit')
            out.append((fallback or day, region, brand_of(store), store, item if isinstance(item, str) else str(item),
                        unit if isinstance(unit, str) else (str(unit) if unit is not None else ''), float(q), name))
    wb.close()
    return [x for x in out if x[0] is not None]


if __name__ == '__main__':
    import collections
    for p in sys.argv[1:]:
        rows = read_daily(p)
        print(os.path.basename(p), len(rows), dict(collections.Counter((r[0].isoformat(), r[7]) for r in rows)))
