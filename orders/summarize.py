"""스마트스토어 주문 엑셀 -> 부평/송도 취합표.
사용: python3 summarize.py 결과.xlsx 기존=주문1.xlsx 신규=주문2.xlsx [신규=...]
기존 = 송장을 이미 뽑은 미출고, 신규 = 송장을 안 뽑은 주문.
상품주문번호가 겹치면 먼저 적은 파일 것만 남긴다.
옵션 분류는 options.json: [구분, 묶은 제품, (확인 전이면) 물어볼 내용]"""
import collections as C, json, pathlib, re, sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# 스마트스토어 다운로드 파일의 열 위치 (0부터)
LINE, ORDER, NAME, PRODUCT, PAID, OPTION, QTY, PHONE, PHONE2, ADDRESS, ZIP, MEMO = 0, 1, 11, 12, 17, 21, 23, 45, 46, 47, 51, 52
KINDS = ['기존', '신규']
GROUPS = ['두쫀쿠 일반', '두쫀쿠 대왕', '두쫀쿠 미니', '부평 기타', '모찌 케이크', '과일 모찌', '송도 기타', '확인 필요']
PLACES = ['부평', '송도', '확인 필요']
OPTIONS = json.loads((pathlib.Path(__file__).parent / 'options.json').read_text(encoding='utf-8'))
DATE_REQUEST = re.compile(r'\d+\s*일|이후|날짜|까지|아무도')


def option(r):
    return str(r[OPTION] or r[PRODUCT]).split(': ')[-1].strip()


def plain(name):
    """표기만 다른 이름을 같게: 띄어쓰기, new, 황홀스레, 중량·알 수·행사 표시, 두바이쫀득쿠키=두쫀쿠"""
    name = re.sub(r'\((\d+g|5알|리뉴얼|런칭특가)\)|\s|^new|황홀스레', '', name)
    return re.sub(r'^new', '', name).replace('두바이쫀득쿠키', '두쫀쿠')


ALIASES = C.defaultdict(set)
for _k, _v in OPTIONS.items():
    ALIASES[plain(_k)].add(tuple(_v))


def lookup(r):
    """분류표에 있으면 그대로, 표기만 다르면 같은 제품으로, 아니면 None"""
    name = option(r)
    if name in OPTIONS:
        return OPTIONS[name]
    same = ALIASES.get(plain(name), ())
    return next(iter(same)) if len(same) == 1 else None


def classify(r):
    """(구분, 묶은 제품)"""
    return tuple((lookup(r) or ('확인 필요', option(r)))[:2])


def question(r):
    """사용자 확인이 아직 안 된 옵션이면 물어볼 내용"""
    known = lookup(r)
    if known is None:
        return '처음 보는 옵션이에요. 어떤 제품이고 어디서 나가나요?'
    return known[2] if len(known) > 2 else ''


def place(groups):
    """한 주문에 든 제품 구분 -> 출고지"""
    if groups & {'과일 모찌', '송도 기타'}:
        return '송도'
    if '확인 필요' in groups:
        return '확인 필요'
    if groups == {'모찌 케이크'}:
        return '송도'
    return '부평'


def load(sources):
    """[(종류, 경로)] -> [(종류, 행)]"""
    rows, dup = {}, 0
    for kind, p in sources:
        found = 0
        for r in load_workbook(p).active.iter_rows(values_only=True):
            if not re.fullmatch(r'\d{16}', str(r[LINE] or '')):
                if r[LINE] and re.search(r'\d', str(r[LINE])):
                    sys.exit(f'{p}: 상품주문번호가 깨졌습니다: {r[LINE]!r}')
                continue
            if not r[PAID] or not str(r[QTY]).isdigit():
                sys.exit(f'{p}: 열 위치가 예상과 다릅니다 (상품주문 {r[LINE]})')
            found += 1
            if str(r[LINE]) in rows:
                dup += 1
            else:
                rows[str(r[LINE])] = (kind, r)
        print(f'{kind} {p}: {found}건')
    print(f'중복 {dup}건 제외, 총 {len(rows)}건')
    return list(rows.values())


def pack(rows):
    """같은 종류 안에서 받는 사람·전화·주소가 같으면 한 상자. 기존 먼저, 결제일시 순."""
    boxes = C.defaultdict(list)
    for kind, r in rows:
        boxes[kind, r[NAME], r[PHONE], r[ADDRESS]].append(r)
    boxes = [(k[0], sorted(v, key=lambda r: (str(r[PAID]), str(r[LINE])))) for k, v in boxes.items()]
    return sorted(boxes, key=lambda b: (KINDS.index(b[0]), str(b[1][0][PAID]), str(b[1][0][ORDER])))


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


def shipping(out, p, boxes, dated):
    """출고지별 택배 목록 (한 상자에 한 줄). 송장이 중복 출력되지 않게 신규와 기존은 파일을 나눈다."""
    for kind, title in (('신규', '신규_송장뽑기'), ('기존', '기존_송장뽑지마세요')):
        if not any(b[0] == kind for b in boxes):
            continue
        wb = Workbook()
        wb.remove(wb.active)
        ws = sheet(wb, title, [('순번', 6), ('받는분', 12), ('전화번호', 16), ('전화번호2', 16), ('우편번호', 10), ('주소', 56), ('내용물', 48),
                               ('총 수량', 9), ('배송메시지', 34), ('결제일시', 17), ('주문번호', 22)])
        for i, v in enumerate((b[2] for b in boxes if b[0] == kind), 2):
            items = C.Counter()
            for r in v:
                items[classify(r)[1]] += int(r[QTY])
            memo = ' / '.join(dict.fromkeys(str(r[MEMO]) for r in v if r[MEMO]))
            write(ws, i, [i - 1, v[0][NAME], v[0][PHONE], v[0][PHONE2], str(v[0][ZIP]), v[0][ADDRESS],
                          '\n'.join(f'{n} x {q}' for n, q in items.items()), sum(items.values()), memo or None, v[0][PAID],
                          '\n'.join(dict.fromkeys(str(r[ORDER]) for r in v))], YELLOW if id(v) in dated else None, wrap=(6, 7, 9, 11))
            ws.row_dimensions[i].height = 17 * max(2, len(items))
        ws.auto_filter.ref = ws.dimensions
        wb.save(out.with_name(f'{out.stem}_{p}_{title}.xlsx'))


def main(out, sources):
    boxes = [(kind, place({classify(r)[0] for r in v}), v) for kind, v in pack(load(sources))]
    everything = [r for *_, v in boxes for r in v]
    total, asks = C.Counter(), C.Counter()
    for r in everything:
        total[classify(r)] += int(r[QTY])
        if question(r):
            asks[option(r), *classify(r), question(r)] += int(r[QTY])
    unsure = {k[2] for k in asks}

    wb = Workbook()
    wb.remove(wb.active)
    ws = sheet(wb, '취합표', [('구분', 18), ('제품', 34), ('부평 기존', 11), ('부평 신규', 11), ('부평 합계', 11), ('송도 기존', 11),
                           ('송도 신규', 11), ('송도 합계', 11), ('확인 필요', 11), ('전체 합계', 11)], 4)
    ws['A1'], ws['A1'].font = f'주문 취합표 (상품주문 {len(everything)}건)', Font(name=FONT, bold=True, size=14)
    ws['A2'], ws['A2'].font = '기존 = 송장 뽑은 미출고 / 신규 = 송장 안 뽑은 주문 / 노란색 = 이름 확인 전', Font(name=FONT)
    count = C.Counter((p, k) for k, p, _ in boxes)

    def line(n, label, cell, *style):
        b, s = ([cell(p, k) for k in KINDS] for p in PLACES[:2])
        write(ws, n, [*label, *b, f'=C{n}+D{n}', *s, f'=F{n}+G{n}', cell(PLACES[2], None), f'=E{n}+H{n}+I{n}'], *style)

    line(5, ['택배 상자 수', ''], lambda p, k: count[p, k] if k else sum(count[p, x] for x in KINDS), YELLOW, True)
    n, subs = 6, []
    for g in GROUPS:
        items = sorted((k for k in total if k[0] == g), key=lambda k: -total[k])
        if not items:
            continue
        start = n
        for _, name in items:
            line(n, [g, name], lambda p, k: f"=SUMIFS('{p} 주문'!$H:$H,'{p} 주문'!$G:$G,$B{n}"
                 + (f",'{p} 주문'!$B:$B,\"{k}\")" if k else ')'), YELLOW if name in unsure else None)
            n += 1
        write(ws, n, [g + ' 소계', ''] + [f'=SUM({c}{start}:{c}{n - 1})' for c in 'CDEFGHIJ'], BLUE, True)
        subs.append(n)
        n += 1
    write(ws, n, ['제품 합계', ''] + ['=' + '+'.join(f'{c}{s}' for s in subs) for c in 'CDEFGHIJ'], YELLOW, True)

    ws = sheet(wb, '이름 확인', [('스토어 옵션명', 48), ('구분', 16), ('지금 적은 이름', 34), ('수량', 8), ('확인할 내용', 46), ('답', 24)])
    for i, ((o, g, name, q), c) in enumerate(asks.items(), 2):
        write(ws, i, [o, g, name, c, q, None])

    dated = {id(v) for *_, v in boxes if any(DATE_REQUEST.search(str(r[MEMO] or '')) for r in v)}
    ws = sheet(wb, '배송 날짜 요청', [('종류', 8), ('결제일시', 18), ('주문번호', 20), ('수취인', 12), ('배송메시지', 70), ('출고지', 12)])
    for i, (kind, p, v) in enumerate((b for b in boxes if id(b[2]) in dated), 2):
        r = next(r for r in v if DATE_REQUEST.search(str(r[MEMO] or '')))
        write(ws, i, [kind, r[PAID], r[ORDER], r[NAME], r[MEMO], p])

    for p in PLACES:
        ws = sheet(wb, p + ' 주문', [('순번', 7), ('종류', 8), ('결제일시', 17), ('주문번호', 20), ('수취인', 12), ('스토어 옵션명', 32),
                                    ('묶은 제품', 34), ('수량', 8), ('배송메시지', 46), ('전화번호', 16), ('우편번호', 10), ('주소', 70)])
        i = 2
        for no, (kind, _, v) in enumerate((b for b in boxes if b[1] == p), 1):
            for r in v:
                write(ws, i, [no, kind, r[PAID], r[ORDER], r[NAME], option(r), classify(r)[1], int(r[QTY]), r[MEMO],
                              r[PHONE], str(r[ZIP]), r[ADDRESS]],
                      YELLOW if id(v) in dated else BLUE if no % 2 else None, wrap=(9, 12))
                i += 1
        ws.auto_filter.ref = ws.dimensions
    wb.save(out)
    for p in PLACES:
        shipping(pathlib.Path(out), p, [b for b in boxes if b[1] == p], dated)

    print('택배 상자:', dict(count), '제품 수:', sum(total.values()))
    print('여러 주문을 한 상자로:', [v[0][NAME] for *_, v in boxes if len({r[ORDER] for r in v}) > 1])
    print('표기만 달라 자동으로 합친 옵션:', {option(r): classify(r)[1] for r in everything if option(r) not in OPTIONS and lookup(r)})
    print('날짜 요청:', len(dated), '확인할 옵션:', len(asks))


if __name__ == '__main__':
    given = [a.split('=', 1) for a in sys.argv[2:]]
    if not given or any(len(a) != 2 or a[0] not in KINDS for a in given):
        sys.exit(__doc__)
    main(sys.argv[1], given)
