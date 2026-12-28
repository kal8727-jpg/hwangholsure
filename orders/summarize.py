"""스마트스토어 주문 엑셀 -> 부평/송도 취합표.
사용: python3 summarize.py 결과.xlsx 주문1.xlsx [주문2.xlsx ...]
여러 파일은 합치고 상품주문번호로 중복을 뺀다. 옵션 분류는 options.json."""
import collections as C, json, pathlib, re, sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# 스마트스토어 다운로드 파일의 열 위치 (0부터)
LINE, ORDER, NAME, PRODUCT, PAID, OPTION, QTY, MEMO = 0, 1, 11, 12, 17, 21, 23, 52
GROUPS = ['두쫀쿠 일반', '두쫀쿠 대왕', '두쫀쿠 미니', '기타 쿠키', '모찌 케이크', '과일 모찌', '송도 기타', '확인 필요']
PLACES = ['부평', '송도', '확인 필요']
OPTIONS = json.loads((pathlib.Path(__file__).parent / 'options.json').read_text(encoding='utf-8'))
DATE_REQUEST = re.compile(r'\d+\s*일|이후|날짜|까지|부재중|아무도')


def option(r):
    return str(r[OPTION] or r[PRODUCT]).split(': ')[-1].strip()


def classify(r):
    return tuple(OPTIONS.get(option(r), ('확인 필요', option(r))))


def place(groups):
    """한 주문에 든 제품 구분 -> 출고지"""
    if groups & {'과일 모찌', '송도 기타'}:
        return '송도'
    if '확인 필요' in groups:
        return '확인 필요'
    if groups == {'모찌 케이크'}:
        return '송도'
    return '부평'


def load(paths):
    rows, dup = {}, 0
    for p in paths:
        found = 0
        for r in load_workbook(p).active.iter_rows(values_only=True):
            if not re.fullmatch(r'\d{16}', str(r[LINE] or '')):
                if r[LINE] and re.search(r'\d', str(r[LINE])):
                    sys.exit(f'{p}: 상품주문번호가 깨졌습니다: {r[LINE]!r}')
                continue
            if not r[PAID] or not str(r[QTY]).isdigit():
                sys.exit(f'{p}: 열 위치가 예상과 다릅니다 (상품주문 {r[LINE]})')
            found += 1
            dup += str(r[LINE]) in rows
            rows[str(r[LINE])] = r
        print(f'{p}: {found}건')
    print(f'중복 {dup}건 제외, 총 {len(rows)}건')
    first = {}
    for r in rows.values():
        first[r[ORDER]] = min(str(r[PAID]), first.get(r[ORDER], '9'))
    return sorted(rows.values(), key=lambda r: (first[r[ORDER]], str(r[ORDER]), str(r[LINE])))


FONT = '맑은 고딕'
HEAD, YELLOW, BLUE = (PatternFill('solid', fgColor=c) for c in ('1F3864', 'FFF2CC', 'DDE6F3'))
BOX = Border(*[Side(style='thin', color='BFBFBF')] * 4)


def write(ws, n, values, fill=None, bold=False, color='000000', wrap=()):
    for i, v in enumerate(values, 1):
        c = ws.cell(n, i, v)
        c.font, c.border = Font(name=FONT, bold=bold, color=color), BOX
        c.alignment = Alignment(vertical='center', wrap_text=i in wrap)
        if fill:
            c.fill = fill
        if hasattr(v, 'year'):
            c.number_format = 'mm/dd hh:mm:ss'


def sheet(wb, title, cols, top=1):
    ws = wb.create_sheet(title)
    write(ws, top, [c for c, _ in cols], HEAD, True, 'FFFFFF')
    for i, (_, w) in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(top + 1, 1)
    ws.print_title_rows = f'{top}:{top}'
    ws.page_setup.paperSize, ws.page_setup.fitToHeight = 9, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if len(cols) > 6:
        ws.page_setup.orientation = 'landscape'
    return ws


def main(out, paths):
    rows = load(paths)
    kinds = {r[LINE]: classify(r) for r in rows}
    orders = C.OrderedDict()
    for r in rows:
        orders.setdefault(r[ORDER], []).append(r)
    where = {o: place({kinds[r[LINE]][0] for r in v}) for o, v in orders.items()}
    dated = {o for o, v in orders.items() if any(DATE_REQUEST.search(str(r[MEMO] or '')) for r in v)}
    split = {p: [r for r in rows if where[r[ORDER]] == p] for p in PLACES}
    total = C.Counter()
    for r in rows:
        total[kinds[r[LINE]]] += int(r[QTY])

    wb = Workbook()
    wb.remove(wb.active)
    ws = sheet(wb, '취합표', [('구분', 18), ('제품', 34), ('부평', 11), ('송도', 11), ('확인 필요', 11), ('합계', 11)], 4)
    ws['A1'], ws['A1'].font = f'주문 취합표 ({len(rows)}건)', Font(name=FONT, bold=True, size=14)
    ws['A2'], ws['A2'].font = f'결제 {rows[0][PAID]} ~ {max(str(r[PAID]) for r in rows)}', Font(name=FONT)
    write(ws, 5, ['주문(택배) 수', ''] + [list(where.values()).count(p) for p in PLACES] + ['=SUM(C5:E5)'], YELLOW, True)
    n, subs = 6, []
    for g in GROUPS:
        items = sorted((k for k in total if k[0] == g), key=lambda k: -total[k])
        if not items:
            continue
        start = n
        for _, name in items:
            sums = [f"=SUMIFS('{p} 주문'!$G:$G,'{p} 주문'!$F:$F,$B{n})" for p in PLACES]
            write(ws, n, [g, name, *sums, f'=SUM(C{n}:E{n})'])
            n += 1
        write(ws, n, [g + ' 소계', ''] + [f'=SUM({c}{start}:{c}{n - 1})' for c in 'CDEF'], BLUE, True)
        subs.append(n)
        n += 1
    write(ws, n, ['제품 합계', ''] + ['=' + '+'.join(f'{c}{s}' for s in subs) for c in 'CDEF'], YELLOW, True)

    ws = sheet(wb, '배송 날짜 요청', [('결제일시', 18), ('주문번호', 20), ('수취인', 12), ('배송메시지', 70), ('출고지', 12)])
    for i, o in enumerate(sorted(dated, key=list(orders).index), 2):
        r = orders[o][0]
        write(ws, i, [r[PAID], o, r[NAME], r[MEMO], where[o]])

    for p in PLACES:
        ws = sheet(wb, p + ' 주문', [('순번', 7), ('결제일시', 17), ('주문번호', 20), ('수취인', 12), ('스토어 옵션명', 32),
                                    ('묶은 제품', 34), ('수량', 8), ('배송메시지', 46)])
        no = {}
        for i, r in enumerate(split[p], 2):
            k = no.setdefault(r[ORDER], len(no) + 1)
            write(ws, i, [k, r[PAID], r[ORDER], r[NAME], option(r), kinds[r[LINE]][1], int(r[QTY]), r[MEMO]],
                  YELLOW if r[ORDER] in dated else BLUE if k % 2 else None, wrap=(8,))
        ws.auto_filter.ref = ws.dimensions
    wb.save(out)

    print('택배:', dict(C.Counter(where.values())), '제품 수:', sum(total.values()))
    print('날짜 요청 주문:', len(dated))
    print('처음 보는 옵션:', [k[1] for k in total if k[0] == '확인 필요'] or '없음')


if __name__ == '__main__':
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2:])
