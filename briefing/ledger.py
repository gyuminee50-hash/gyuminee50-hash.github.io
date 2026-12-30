"""
용돈 가계부 자동 기록 (규민 가계부.xlsx → '카드내역' + '용돈 대시보드')

폰(MacroDroid)이 하나카드·KB국민카드·카카오페이 결제 알림을 비공개 저장소 trade-inbox 에
제목 '결제' 이슈로 넣으면, 투자일지 프로세스가 5분마다 poll() 을 호출해서:
  1) 알림 해석 (AI → JSON, 금액은 원문에 실제 있는지 검증)
  2) 같은 금액이 10분 안에 이미 있으면 중복으로 보고 건너뜀 (카드앱 + 카카오페이 이중 알림)
  3) 카드내역 시트에 한 줄 추가 → 대시보드는 엑셀 수식이라 열면 자동 계산
엑셀이 열려 있으면 저장을 못 하므로 이슈를 남겨두고 다음 회차에 재시도.
"""
import os, re, json, time, datetime
from pathlib import Path

import groq_client

import paths
LEDGER_PATH = Path(paths.household())
CARD_SHEET  = '카드내역'
DASH_SHEET  = '용돈 대시보드'
CATEGORIES  = ['식비', '카페·간식', '술·모임', '교통', '쇼핑', '생활·통신', '취미·여가', '구독', '기타']
HEADERS     = ['날짜', '시간', '가게', '금액', '분류', '결제수단', '메모', '알림 원문']
KST         = datetime.timezone(datetime.timedelta(hours=9))


# ── 시트 만들기 (없을 때만) ─────────────────────────────────────────
def setup(wb):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import CellIsRule, FormulaRule

    navy, light, yellow = '1F3864', 'EEF3FA', 'FFF2CC'
    hdr_font = Font(bold=True, color='FFFFFF')
    thin = Side(style='thin', color='C9D3E3')
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    changed = False

    if CARD_SHEET not in wb.sheetnames:
        ws = wb.create_sheet(CARD_SHEET, 0)
        ws.append(HEADERS)
        for c, w in zip('ABCDEFGH', (12, 8, 24, 12, 12, 14, 20, 60)):
            ws.column_dimensions[c].width = w
        for cell in ws[1]:
            cell.font, cell.fill = hdr_font, PatternFill('solid', fgColor=navy)
            cell.alignment = Alignment(horizontal='center')
        ws.freeze_panes = 'A2'
        dv = DataValidation(type='list', formula1='"' + ','.join(CATEGORIES) + '"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add('E2:E5000')
        changed = True

    if DASH_SHEET not in wb.sheetnames:
        d = wb.create_sheet(DASH_SHEET, 0)
        K = f"'{CARD_SHEET}'"
        rng = lambda col: f"{K}!${col}:${col}"
        period = f'{rng("A")},">="&$C$6,{rng("A")},"<="&$E$6'
        for c, w in zip('ABCDEFGHIJK', (2, 20, 20, 4, 14, 26, 3, 12, 22, 12, 12)):
            d.column_dimensions[c].width = w
        d['B2'] = '💰 용돈 대시보드'
        d['B2'].font = Font(size=18, bold=True, color=navy)

        rows = [
            (4,  '한 달 용돈',        700000, '#,##0"원"'),
            (5,  '시작일 (매달 며칠)', 1,     '0"일"'),
            (6,  '이번 기간',
                 '=IF(DAY(TODAY())>=C5,DATE(YEAR(TODAY()),MONTH(TODAY()),C5),DATE(YEAR(TODAY()),MONTH(TODAY())-1,C5))',
                 'm"/"d'),
            (8,  '쓴 돈',             f'=SUMIFS({rng("D")},{period})', '#,##0"원"'),
            (9,  '남은 돈',           '=C4-C8', '#,##0"원";[Red]-#,##0"원"'),
            (10, '사용률',            '=IF(C4=0,0,C8/C4)', '0%'),
            (11, '남은 날',           '=MAX(0,E6-TODAY()+1)', '0"일"'),
            (12, '하루에 쓸 수 있는 돈', '=IF(C11=0,0,MAX(0,C9)/C11)', '#,##0"원"'),
            (13, '기간 경과',         '=MIN(1,(TODAY()-C6+1)/(E6-C6+1))', '0%'),
            (14, '페이스',
                 '=IF(C10>C13+0.05,"⚠️ 쓰는 속도가 빨라요",IF(C10<C13-0.05,"👍 여유 있어요","🙂 딱 맞게 쓰는 중"))', None),
        ]
        for r, label, val, fmt in rows:
            d[f'B{r}'], d[f'C{r}'] = label, val
            d[f'B{r}'].font = Font(bold=True, color='404040')
            if fmt:
                d[f'C{r}'].number_format = fmt
            d[f'C{r}'].alignment = Alignment(horizontal='right')
        d['D6'], d['E6'] = '~', '=EDATE(C6,1)-1'
        d['E6'].number_format = 'm"/"d'
        for r in (4, 5):
            d[f'C{r}'].fill = PatternFill('solid', fgColor=yellow)       # 입력 칸
        d['F4'] = '← 노란 칸은 직접 바꿔도 돼요'
        d['F4'].font = Font(italic=True, color='808080', size=9)
        d['C9'].font = Font(size=16, bold=True, color=navy)
        d['C14'].alignment = Alignment(horizontal='left')
        d['E10'] = '=REPT("█",MIN(20,ROUND(C10*20,0)))&REPT("░",MAX(0,20-ROUND(C10*20,0)))'
        d['E10'].font = Font(color='2F75B5')
        d.merge_cells('E10:F10')

        # 분류별
        d['B16'], d['C16'], d['D16'], d['E16'] = '분류', '금액', '', '비중'
        for i, cat in enumerate(CATEGORIES):
            r = 17 + i
            d[f'B{r}'] = cat
            d[f'C{r}'] = f'=SUMIFS({rng("D")},{rng("E")},B{r},{period})'
            d[f'C{r}'].number_format = '#,##0'
            d[f'E{r}'] = f'=IF($C$8=0,0,C{r}/$C$8)'
            d[f'E{r}'].number_format = '0%'
            d[f'F{r}'] = f'=REPT("▇",ROUND(E{r}*20,0))'
            d[f'F{r}'].font = Font(color='2F75B5')
        last_cat = 16 + len(CATEGORIES)
        r = last_cat + 1
        d[f'B{r}'] = '(분류 없음)'
        d[f'C{r}'] = f'=C8-SUM(C17:C{last_cat})'
        d[f'C{r}'].number_format = '#,##0'

        # 월별 지출 (최근 6기간)
        d['H4'], d['I4'], d['J4'] = '기간 시작', '쓴 돈', '남은 돈'
        for k in range(6):
            rr = 5 + k
            d[f'H{rr}'] = f'=EDATE($C$6,-{k})'
            d[f'H{rr}'].number_format = 'yy"/"m"/"d'
            d[f'I{rr}'] = (f'=SUMIFS({rng("D")},{rng("A")},">="&H{rr},{rng("A")},"<"&EDATE(H{rr},1))')
            d[f'I{rr}'].number_format = '#,##0'
            d[f'J{rr}'] = f'=$C$4-I{rr}'
            d[f'J{rr}'].number_format = '#,##0;[Red]-#,##0'

        # 최근 결제 10건
        d['H13'], d['I13'], d['J13'], d['K13'] = '최근 결제', '가게', '금액', '분류'
        n = f"COUNTA({rng('A')})"
        for k in range(1, 11):
            rr = 13 + k
            for col, src in zip('HIJK', 'ACDE'):
                d[f'{col}{rr}'] = f'=IF({n}-{k}<1,"",INDEX({rng(src)},{n}-{k}+1))'
            d[f'H{rr}'].number_format = 'm"/"d'
            d[f'J{rr}'].number_format = '#,##0'

        for cell_range in ('B16:F16', 'H4:J4', 'H13:K13'):
            for row in d[cell_range]:
                for cell in row:
                    cell.font, cell.fill = hdr_font, PatternFill('solid', fgColor=navy)
                    cell.alignment = Alignment(horizontal='center')
        for row in d['B4:C14']:
            for cell in row:
                cell.border = box
        d.conditional_formatting.add('C9', CellIsRule(operator='lessThan', formula=['0'],
                                     fill=PatternFill('solid', fgColor='F8D7DA')))
        d.sheet_view.showGridLines = False
        changed = True

    if DASH_SHEET in wb.sheetnames and wb[DASH_SHEET]['H25'].value != BUDGET_BASE_LABEL:
        _budget_block(wb[DASH_SHEET], Font, PatternFill, Alignment, box, navy, yellow, hdr_font)
        changed = True

    if DASH_SHEET in wb.sheetnames and wb[DASH_SHEET]['H3'].value != MONTHS_LABEL:
        _month_table(wb[DASH_SHEET], Font, PatternFill)
        changed = True

    if _drop_account(wb, PatternFill):        # 계좌 관리는 안 하기로 함 (2026-12-21) — 남아 있으면 정리
        changed = True

    if changed:
        # 대시보드 → 카드내역 순서로 맨 앞에
        order = [DASH_SHEET, CARD_SHEET]
        wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else 99)
        wb.active = 0
    return changed


# ── 예산 기간 (기본: 매달 1일~말일 70만원 / 예외 기간은 표에 적으면 그 기간·예산 적용) ──
BUDGET_BASE_LABEL = '기본 한 달 용돈'


def _budget_block(d, Font, PatternFill, Alignment, box, navy, yellow, hdr_font):
    import datetime as _dt
    K = f"'{CARD_SHEET}'"
    rng = lambda col: f"{K}!${col}:${col}"
    hs, he, hb = '$H$27:$H$29', '$I$27:$I$29', '$J$27:$J$29'
    on = f'(TODAY()>={hs})*(TODAY()<={he})'
    d['H25'], d['J25'] = BUDGET_BASE_LABEL, 700000
    d['J25'].number_format = '#,##0"원"'
    d['J25'].fill = PatternFill('solid', fgColor=yellow)
    d['H25'].font = Font(bold=True, color='404040')
    d['H26'], d['I26'], d['J26'], d['K26'] = '예외 시작', '예외 끝', '예산', ''
    for c in ('H26', 'I26', 'J26'):
        d[c].font, d[c].fill = hdr_font, PatternFill('solid', fgColor=navy)
        d[c].alignment = Alignment(horizontal='center')
    d['H27'], d['I27'], d['J27'] = _dt.date(2026, 12, 21), _dt.date(2026, 12, 31), 240000
    for r in (27, 28, 29):
        for c in 'HIJ':
            d[f'{c}{r}'].fill = PatternFill('solid', fgColor=yellow)
            d[f'{c}{r}'].border = box
        d[f'H{r}'].number_format = d[f'I{r}'].number_format = 'yy"/"m"/"d'
        d[f'J{r}'].number_format = '#,##0'
    d['H30'] = '지금 예외 적용'
    d['I30'] = f'=SUMPRODUCT({on})'
    d['J30'] = '=IF(I30>0,"예외 기간","기본(1일~말일)")'
    d['H31'] = '예외가 없으면 매달 1일~말일 기본 용돈. 노란 칸 직접 고쳐도 돼요'
    d['H31'].font = d['H30'].font = Font(italic=True, color='808080', size=9)

    # 이번 기간 = 예외 기간 안이면 그 기간, 아니면 이번 달 1일~말일
    d['B4'] = '이번 기간 용돈'
    d['C4'] = f'=IF($I$30>0,SUMPRODUCT({on}*{hb}),$J$25)'
    d['C4'].fill = PatternFill(fill_type=None)
    d['B5'], d['C5'] = '기간 기준', '=J30'
    d['C5'].number_format = 'General'
    d['C6'] = f'=IF($I$30>0,SUMPRODUCT({on}*{hs}),DATE(YEAR(TODAY()),MONTH(TODAY()),1))'
    d['E6'] = f'=IF($I$30>0,SUMPRODUCT({on}*{he}),EOMONTH(TODAY(),0))'
    d['F4'] = '← 예산은 오른쪽 아래 표에서 바꿔요'

    # 월별 지출: 달력 월 기준, 그 달에 예외 기간이 있으면 그 예산
    d['H4'] = '월'
    for k in range(6):
        rr = 5 + k
        d[f'H{rr}'] = f'=DATE(YEAR(TODAY()),MONTH(TODAY())-{k},1)'
        d[f'H{rr}'].number_format = 'yy"/"m'
        d[f'I{rr}'] = f'=SUMIFS({rng("D")},{rng("A")},">="&H{rr},{rng("A")},"<"&EDATE(H{rr},1))'
        inm = f'({hs}>=H{rr})*({hs}<EDATE(H{rr},1))'
        d[f'J{rr}'] = f'=IF(SUMPRODUCT({inm})>0,SUMPRODUCT({inm}*{hb}),$J$25)-I{rr}'


# ── 월별 표: 지난 2달 ~ 앞으로 3달, 오래된 달 → 미래 순 (기록 시작 2026-12 이전은 안 보임) ──
MONTHS_LABEL = '월별 (지난달 → 앞으로)'
LEDGER_START = '2027,1,1'


def _month_table(d, Font, PatternFill):
    from openpyxl.formatting.rule import FormulaRule
    K = f"'{CARD_SHEET}'"
    rng = lambda col: f"{K}!${col}:${col}"
    hs, hb = '$H$27:$H$29', '$J$27:$J$29'
    d['H3'] = MONTHS_LABEL
    d['H3'].font = Font(bold=True, color='1F3864')
    d['H4'], d['I4'], d['J4'] = '월', '쓴 돈', '남은 돈'
    first = f'MAX(DATE({LEDGER_START}),DATE(YEAR(TODAY()),MONTH(TODAY())-2,1))'
    for k in range(6):
        rr = 5 + k
        d[f'H{rr}'] = f'=EDATE({first},{k})'
        d[f'H{rr}'].number_format = 'yy"년 "m"월"'
        d[f'I{rr}'] = f'=SUMIFS({rng("D")},{rng("A")},">="&H{rr},{rng("A")},"<"&EDATE(H{rr},1))'
        d[f'I{rr}'].number_format = '#,##0'
        inm = f'({hs}>=H{rr})*({hs}<EDATE(H{rr},1))'
        d[f'J{rr}'] = f'=IF(SUMPRODUCT({inm})>0,SUMPRODUCT({inm}*{hb}),$J$25)-I{rr}'
        d[f'J{rr}'].number_format = '#,##0;[Red]-#,##0'
    d.conditional_formatting.add('H5:J10', FormulaRule(
        formula=['AND(TODAY()>=$H5,TODAY()<EDATE($H5,1))'],
        fill=PatternFill('solid', fgColor='FFF2CC'), font=Font(bold=True)))


# ── 계좌 관리 (폐지) ────────────────────────────────────────────────
# 용돈은 '이번 기간 용돈 − 카드내역(실사용액)' 만으로 관리. 계좌내역 시트·계좌 칸은 지움.
OLD_BANK_SHEET, OLD_ACC_TITLE = '계좌내역', '🏦 계좌 / 카드'


def _drop_account(wb, PatternFill):
    changed = False
    if OLD_BANK_SHEET in wb.sheetnames:
        del wb[OLD_BANK_SHEET]
        changed = True
    if DASH_SHEET in wb.sheetnames and wb[DASH_SHEET]['B28'].value == OLD_ACC_TITLE:
        d = wb[DASH_SHEET]
        from openpyxl.styles import Border, Font
        for r in range(28, 37):
            for c in 'BCDEF':
                cell = d[f'{c}{r}']
                cell.value = None
                cell.fill = PatternFill(fill_type=None)
                cell.border = Border()
                cell.font = Font()
        changed = True
    return changed


# ── 알림 해석 ───────────────────────────────────────────────────────
_PROMPT = """아래는 한국 카드/간편결제 앱의 휴대폰 알림이다. JSON 하나만 출력 (설명 금지).
{{"종류":"승인|취소|무시","금액":정수(원),"가게":"가맹점명","결제수단":"하나카드|KB국민카드|카카오페이|기타","월":정수,"일":정수,"시":정수,"분":정수,"분류":"{cats}"}}
- 결제 승인이 아니면(광고, 누적금액 안내, 결제예정 안내, 포인트, 입금) 종류는 "무시".
- 금액은 이번 결제 금액 (누적/잔여 한도 금액 아님). 날짜·시간이 알림에 없으면 null.
- 분류는 가게 이름으로 추정 (편의점 간식/음료는 카페·간식, 마트 장보기는 식비, 주점·이자카야는 술·모임).
알림:
{text}"""


RECORD_SETTLE = False   # 친구한테 받은 돈(카카오페이→계좌 입금)은 기록 안 함 (2026-12-30 사용자 결정)


def _kakao_charge(text):
    """KB스타뱅킹 '출금 … 카카오페이 FBS출금 10,000' = 카카오페이 자동충전 → 그만큼 쓴 걸로 기록.
    카카오페이는 결제 알림이 따로 안 와서 충전액을 지출로 본다 (충전 단위 1만원이라 시차만 조금 있음).
    카카오페이가 아닌 은행 출금(이체 등)은 지출 아님 → 무시."""
    m = re.search(r'입금\(?\s*([\d,]+)', text)
    if m and '카카오' in text and '출금' not in text and not re.search(r'승인|결제', text):
        if not RECORD_SETTLE:
            return {'skip': True}
        # 카카오페이 → 국민 계좌로 옮긴 돈 = 친구한테 받은 정산 → 마이너스로 기록 (분류는 poll에서 원래 결제에 맞춤)
        amt = int(m.group(1).replace(',', ''))
        j = {'종류': '취소', '금액': -amt, '가게': '정산 받음 (카카오페이)', '결제수단': '카카오페이',
             '분류': '기타', '정산': True}
        t = re.search(r'(\d{1,2})/(\d{1,2})\s+(\d{1,2}):(\d{2})', text)
        if t:
            j.update(월=int(t[1]), 일=int(t[2]), 시=int(t[3]), 분=int(t[4]))
        return j
    if '출금' not in text or re.search(r'승인|결제', text):
        return None
    if '카카오' not in text:
        return {'skip': True}
    m = re.search(r'출금\s*([\d,]+)\s*원', text) or re.search(r'FBS출금\s*([\d,]+)', text)
    if not m:
        return None
    amt = int(m.group(1).replace(',', ''))
    t = re.search(r'(\d{1,2})/(\d{1,2})\s+(\d{1,2}):(\d{2})', text)
    j = {'종류': '승인', '금액': amt, '가게': '카카오페이 충전', '결제수단': '카카오페이',
         '분류': '기타', '충전': True}
    if t:
        j.update(월=int(t[1]), 일=int(t[2]), 시=int(t[3]), 분=int(t[4]))
    return j


_NOTICE = re.compile(r'선결제|결제\s*일자|결제일|청구\s*안내|명세서|이벤트|혜택|광고')


def _load_categories(wb):
    """대시보드 '분류' 표에 사용자가 적어둔 분류를 그대로 씀 (엑셀에서 바꾸면 자동 반영)."""
    global CATEGORIES
    if DASH_SHEET not in wb.sheetnames:
        return
    d, cats, start = wb[DASH_SHEET], [], None
    for r in range(1, 60):
        v = d.cell(r, 2).value
        if start is None:
            if v == '분류':
                start = r
            continue
        if not v or str(v).startswith('('):
            break
        cats.append(str(v).strip())
    if len(cats) >= 3:
        CATEGORIES = cats


# ── 하나카드: 알림 본문에 결제 금액이 없음 (금액은 알림 제목에만) ──────────
# 본문: "가게 / 신용(일시불,..) / 12.29 17:39 / 누적이용금액 735,981원"
# → 금액 = 이번 누적 − 직전 누적. 선결제 알림은 누적에서 빼고, 해외결제는 환율로 추정해 누적에 더해 둠.
STATE_PATH = Path(__file__).with_name('ledger_state.json')
LEDGER_FROM = datetime.date(2027, 1, 1)      # 진짜 가계부 시작일 (이전 알림은 기록 안 함)
_HANA = re.compile(r'(?P<shop>[^/\n|]+?)\s*/\s*신용\([^)]*\)\s*/\s*(?P<mo>\d{1,2})\.(?P<d>\d{1,2})\s+'
                   r'(?P<h>\d{1,2}):(?P<mi>\d{2})\s*/\s*누적이용금액\s*(?P<cum>[\d,]+)\s*원')
_HANA_PRE = re.compile(r'([\d,]+)\s*원이?\s*선결제\s*되었')
_HANA_FX = re.compile(r'(?P<mo>\d{1,2})/(?P<d>\d{1,2})\s+(?P<h>\d{1,2}):(?P<mi>\d{2})\s*/\s*해외\s*/\s*승인\s*/\s*'
                      r'(?P<cur>[A-Z]{3})\s*(?P<amt>[\d,.]+)\s*/\s*(?P<shop>[^\n|]+)')


def _st_load():
    try:
        return json.loads(STATE_PATH.read_text(encoding='utf-8'))
    except Exception:
        return {}


def _st_save(st):
    STATE_PATH.write_text(json.dumps(st, ensure_ascii=False, indent=1), encoding='utf-8')


def _classify(shop, amt, pay='하나카드'):
    """가게 이름만으로 분류 (AI). 실패하면 '기타'/첫 분류."""
    try:
        j = parse_payment(f'{pay} 승인 {amt}원 {shop}')
        if j and not j.get('skip') and j.get('분류') in CATEGORIES:
            return j['분류']
    except Exception:
        pass
    return '기타' if '기타' in CATEGORIES else CATEGORIES[-1]


def _hana_parse(text, num, st):
    """하나카드 본문 형식이면 dict, 아니면 None. st(상태)는 호출한 쪽이 저장."""
    done = st.setdefault('done', {})
    key = str(num)
    m = _HANA_PRE.search(text)
    if m and '선결제' in text:
        if key not in done:
            st['hana_cum'] = st.get('hana_cum', 0) - int(m.group(1).replace(',', ''))
            done[key] = 0
        return {'skip': True}
    m = _HANA_FX.search(text)
    if m:
        amt = done.get(key)
        if amt is None:
            try:
                import quotes
                rate = quotes.usd_krw() if m['cur'] == 'USD' else None
            except Exception:
                rate = None
            if not rate:
                return None
            amt = round(float(m['amt'].replace(',', '')) * rate * 1.0125)   # 해외수수료 약 1.25% 포함 추정
            st['hana_cum'] = st.get('hana_cum', 0) + amt
            st['fx_pending'] = True                      # 다음 차액 계산에 오차가 섞일 수 있음
            done[key] = amt
        shop = m['shop'].strip()
        return {'종류': '승인', '금액': amt, '가게': shop, '결제수단': '하나카드', '분류': _classify(shop, amt),
                '월': int(m['mo']), '일': int(m['d']), '시': int(m['h']), '분': int(m['mi']),
                '메모': f"해외 {m['cur']} {m['amt']} (원화 추정)"}
    m = _HANA.search(text)
    if not m:
        return None
    cum = int(m['cum'].replace(',', ''))
    mo = int(m['mo'])
    amt, memo = done.get(key), st.setdefault('memo', {}).get(key, '')
    if amt is None:
        # 1) 알림 제목까지 오면 그 금액이 정답 (누적 금액은 빼고 찾음)
        rest = re.sub(r'누적이용금액\s*[\d,]+\s*원', '', text)
        t = re.findall(r'(?<![\d.,])(\d{1,3}(?:,\d{3})+|\d+)\s*원', rest)
        last, last_mo = st.get('hana_cum'), st.get('hana_mo')
        if t:
            amt = int(t[0].replace(',', ''))
        elif last_mo is not None and mo != last_mo:          # 새 달(1일) → 누적이 0부터 다시
            amt, memo = cum, '금액=누적이용금액 (새 달 첫 결제)'
        elif last is not None and cum > last:
            amt, memo = cum - last, '금액=누적이용금액 차이'
            if st.pop('fx_pending', False):
                memo = '⚠️ 해외결제 추정 때문에 금액이 조금 틀릴 수 있음 — 하나카드 앱 금액 확인'
        else:
            return None
        st['hana_cum'], st['hana_mo'] = cum, mo
        done[key] = amt
        st['memo'][key] = memo
    shop = re.sub(r'^\(주\)|^주식회사|\(주\)$', '', m['shop'].strip()).strip()
    return {'종류': '승인', '금액': amt, '가게': shop, '결제수단': '하나카드', '분류': _classify(shop, amt),
            '월': mo, '일': int(m['d']), '시': int(m['h']), '분': int(m['mi']), '메모': memo}


def parse_payment(text):
    # '모든 알림'으로 받으므로 금액 없는 알림·안내/광고는 AI 호출 없이 바로 무시
    if not re.search(r'[\d,]+\s*원|[입출]금\(?\s*[\d,]+', text) or (_NOTICE.search(text) and '누적이용금액' not in text):
        return {'skip': True}
    kc = _kakao_charge(text)
    if kc:
        return kc
    raw = groq_client.call(_PROMPT.format(cats='|'.join(CATEGORIES), text=text[:800]),
                           max_tokens=200, temperature=0)
    m = re.search(r'\{.*\}', raw, re.S)
    if not m:
        return None
    j = json.loads(m.group(0))
    if j.get('종류') not in ('승인', '취소'):
        return {'skip': True}
    amt = int(j.get('금액') or 0)
    if amt <= 0 or str(amt) not in re.sub(r'[,\s]', '', text):
        return None                                   # 원문에 없는 금액(AI 착오)이면 기록 안 함
    if j.get('분류') not in CATEGORIES:
        j['분류'] = '기타'
    if '하나' in text or '누적이용금액' in text:     # 하나Pay 알림 본문엔 카드사 이름이 없음
        j['결제수단'] = '하나카드'
    elif '국민' in text or 'KB' in text.upper():
        j['결제수단'] = 'KB국민카드'
    j['금액'] = -amt if j['종류'] == '취소' else amt
    return j


# ── 기록 ────────────────────────────────────────────────────────────
def _when(j, created_at):
    now = datetime.datetime.fromisoformat(created_at.replace('Z', '+00:00')).astimezone(KST)
    try:
        if j.get('월') and j.get('일'):
            y = now.year - (1 if int(j['월']) > now.month else 0)    # 12월 알림을 1월에 처리하는 경우
            return datetime.datetime(y, int(j['월']), int(j['일']),
                                     int(j.get('시') or now.hour), int(j.get('분') or now.minute))
    except Exception:
        pass
    return now.replace(tzinfo=None)


def _is_dup(ws, when, amount, window=600):
    for row in ws.iter_rows(min_row=max(2, ws.max_row - 40), values_only=True):
        if not row[0] or row[3] != amount:
            continue
        try:
            t = datetime.datetime.combine(row[0].date() if hasattr(row[0], 'date') else row[0],
                                          datetime.time.fromisoformat(str(row[1])))
            if abs((t - when).total_seconds()) <= window:
                return True
        except Exception:
            continue
    return False


def _settle_target(ws, j):
    """정산 받은 돈 → 최근 7일 안에 그 금액보다 큰 결제 중 가장 최근 것의 분류로 (예: 술값 나눠 받음)."""
    amt = -j['금액']
    best = None
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0] or not isinstance(row[3], (int, float)) or row[3] <= amt:
            continue
        dt = row[0].date() if hasattr(row[0], 'date') else row[0]
        if (datetime.date.today() - dt).days <= 7:
            best = row
    if best:
        j['분류'] = best[4] if best[4] in CATEGORIES else j['분류']
        j['메모'] = f'← {best[2]} {best[3]:,}원 정산 받음'


def _normalize(ws, j):
    pay = j.get('결제수단') or ''
    j['결제수단'] = ('카카오페이' if '카카오' in pay else '하나카드' if '하나' in pay
                   else 'KB국민카드' if ('KB' in pay.upper() or '국민' in pay) else pay or '기타')
    # 같은 가게를 전에 기록한 분류가 있으면 그걸 따름 (엑셀에서 고친 분류가 학습됨)
    shop = re.sub(r'\s', '', j.get('가게') or '')
    if j.get('정산'):
        _settle_target(ws, j)
        return j
    if shop:
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[2] and re.sub(r'\s', '', str(row[2])) == shop and row[4] in CATEGORIES:
                j['분류'] = row[4]
    return j


def _append(ws, when, j, text):
    _normalize(ws, j)
    r = ws.max_row + 1
    while r > 2 and ws.cell(r - 1, 1).value is None:
        r -= 1
    vals = [when.date(), when.strftime('%H:%M'), j.get('가게', ''), j['금액'], j['분류'],
            j.get('결제수단', ''), j.get('메모') or '취소' if j['금액'] < 0 else ('자동충전(=사용 추정)' if j.get('충전') else j.get('메모', '')), text.replace('\n', ' ')[:300]]
    for c, v in enumerate(vals, 1):
        ws.cell(r, c, v)
    ws.cell(r, 1).number_format = 'yyyy-mm-dd'
    ws.cell(r, 4).number_format = '#,##0;[Red]-#,##0'


# ── 도넛 차트 (이번 기간 / 지난달 / 누계, 분류별 · 큰 순서 자동 정렬) ──────────
# openpyxl은 저장할 때 기존 차트를 못 살리므로, 저장할 때마다 다시 그려 넣는다.
# 숨은 계산표(흰 글씨): M=분류, N/O/P=금액(이번/지난달/누계), X/Y/Z=정렬용 값, Q~V=큰 순서로 정렬된 표
# 누계 시작일은 대시보드 J35 (노란 칸, 기본 2027-01-01)
CUM_START_CELL = 'J35'


def _charts(wb):
    try:
        import datetime as _dt
        from openpyxl.chart import DoughnutChart
        from openpyxl.chart.series import Series, SeriesLabel
        from openpyxl.chart.data_source import NumDataSource, NumRef, AxDataSource, StrRef
        from openpyxl.chart.label import DataLabelList
        from openpyxl.chart.title import Title
        from openpyxl.chart.text import Text
        from openpyxl.workbook.defined_name import DefinedName
        from openpyxl.styles import Font, PatternFill
        if DASH_SHEET not in wb.sheetnames:
            return
        d = wb[DASH_SHEET]
        head = next((r for r in range(1, 60) if d.cell(r, 2).value == '분류'), None)
        if not head:
            return
        rows = []
        for r in range(head + 1, head + 20):
            v = d.cell(r, 2).value
            if not v or str(v).startswith('('):
                break
            rows.append(r)
        if not rows:
            return
        S, K = f"'{DASH_SHEET}'", f"'{CARD_SHEET}'"
        if d['H35'].value != '누계 시작일':
            d['H35'] = '누계 시작일'
            d['H35'].font = Font(bold=True)
            d[CUM_START_CELL] = _dt.date(2027, 1, 1)
            d[CUM_START_CELL].number_format = 'yyyy-mm-dd'
            d[CUM_START_CELL].fill = PatternFill('solid', fgColor='FFF2CC')
        white = Font(color='FFFFFF', size=8)
        n = len(rows)
        first, last = 17, 16 + n
        prev = f'{K}!$A:$A,">="&(EOMONTH($C$6,-2)+1),{K}!$A:$A,"<="&EOMONTH($C$6,-1)'
        cum = f'{K}!$A:$A,">="&${CUM_START_CELL[0]}${CUM_START_CELL[1:]},{K}!$A:$A,"<="&$E$6'
        for c in range(13, 27):                                     # M:Z 비우기
            for r in range(14, 40):
                d.cell(r, c).value = None
        for i, r in enumerate(rows):
            rr = first + i
            d[f'M{rr}'] = f'=B{r}'
            d[f'N{rr}'] = f'=C{r}'
            d[f'O{rr}'] = f'=SUMIFS({K}!$D:$D,{K}!$E:$E,B{r},{prev})'
            d[f'P{rr}'] = f'=SUMIFS({K}!$D:$D,{K}!$E:$E,B{r},{cum})'
            for src, adj in zip('NOP', 'XYZ'):                    # 같은 금액 순서 꼬임 방지용 미세값
                d[f'{adj}{rr}'] = f'=IF({src}{rr}>0,{src}{rr}+ROW()/1000000,"")'
            for k, (adj, cc, vc) in enumerate((('X', 'Q', 'R'), ('Y', 'S', 'T'), ('Z', 'U', 'V'))):
                d[f'{vc}{rr}'] = f'=IFERROR(LARGE(${adj}${first}:${adj}${last},{i + 1}),"")'
                d[f'{cc}{rr}'] = f'=IF({vc}{rr}="","",INDEX($M${first}:$M${last},MATCH({vc}{rr},${adj}${first}:${adj}${last},0)))'
        # 차트 제목 (합계 포함, 자동)
        d['M14'] = '="이번 기간 ("&TEXT($C$6,"m/d")&"~"&TEXT($E$6,"m/d")&")  "&TEXT(SUM(N17:N%d),"#,##0")&"원"' % last
        d['M15'] = '="지난달 ("&TEXT(EOMONTH($C$6,-1),"m월")&")  "&TEXT(SUM(O17:O%d),"#,##0")&"원"' % last
        d['M16'] = '="누계 ("&TEXT($%s$%s,"yy.m.d")&"~)  "&TEXT(SUM(P17:P%d),"#,##0")&"원"' % (CUM_START_CELL[0], CUM_START_CELL[1:], last)
        for c in range(13, 27):
            for r in range(14, last + 1):
                d.cell(r, c).font = white
        # 0원 분류는 빼고 개수만큼만 차트에 (이름 범위)
        for key, cc, vc, adj in (('cur', 'Q', 'R', 'X'), ('prev', 'S', 'T', 'Y'), ('cum', 'U', 'V', 'Z')):
            cnt = f'MAX(1,COUNT({S}!${adj}${first}:${adj}${last}))'
            for nm, col in ((f'ch_{key}_cat', cc), (f'ch_{key}_val', vc)):
                if nm in wb.defined_names:
                    del wb.defined_names[nm]
                wb.defined_names[nm] = DefinedName(nm, attr_text=f'OFFSET({S}!${col}${first},0,0,{cnt},1)')
        d._charts = []
        top = max(rows) + 3
        for k, (key, tcell) in enumerate((('cur', 'M14'), ('prev', 'M15'), ('cum', 'M16'))):
            ch = DoughnutChart(holeSize=55)
            s = Series()
            s.val = NumDataSource(numRef=NumRef(f=f'[0]!ch_{key}_val'))
            s.cat = AxDataSource(strRef=StrRef(f=f'[0]!ch_{key}_cat'))
            s.tx = None
            ch.series.append(s)
            ch.title = Title(tx=Text(strRef=StrRef(f=f'{S}!${tcell[0]}${tcell[1:]}')), overlay=False)
            ch.dataLabels = DataLabelList()
            ch.dataLabels.showPercent = True
            ch.dataLabels.showVal = ch.dataLabels.showCatName = ch.dataLabels.showSerName = False
            ch.dataLabels.showLeaderLines = False
            ch.legend.position = 'r'
            ch.width, ch.height = 12.5, 7.5
            d.add_chart(ch, f'B{top + k * 16}')
    except Exception as e:
        print(f'  [가계부] 차트 생략: {e}')


_SETUP_DONE = False


def poll(lock=None):
    """'결제' 이슈 처리. 기록한 건수 반환."""
    import openpyxl, trade_inbox
    global _SETUP_DONE
    if not _SETUP_DONE:                     # 대시보드 시트가 없으면 만들어 둠 (엑셀 열려있으면 다음 회차)
        try:
            ensure_setup()
            _SETUP_DONE = True
            print('  [가계부] 대시보드/카드내역 시트 확인 완료')
        except PermissionError:
            pass
        except Exception as e:
            print(f'  [가계부] 시트 준비 실패: {e}')
    try:
        issues = [i for i in trade_inbox._open_issues() if (i.get('title') or '').strip() == '결제']
    except Exception as e:
        print(f'  [가계부] 우편함 조회 실패: {e}')
        return 0
    if not issues:
        return 0
    try:
        wb = openpyxl.load_workbook(LEDGER_PATH)
    except Exception as e:
        print(f'  [가계부] 엑셀 열기 실패, 다음에 재시도: {e}')
        return 0
    setup(wb)
    ws = wb[CARD_SHEET]
    _load_categories(wb)
    done, n = [], 0
    st = _st_load()
    for it in sorted(issues, key=lambda i: i['number']):
        text = (it.get('body') or '').strip()
        try:
            j = _hana_parse(text, it['number'], st) or parse_payment(text)
        except Exception as e:
            print(f'  [가계부] 해석 오류(다음에 재시도): {e}')
            continue
        if j is None:
            done.append((it['number'], '결제 알림 해석 실패 — 기록 안 함'))
            if re.search(r'승인|결제', text):
                trade_inbox._tg(f'⚠️ 결제 알림을 못 읽었어요. 가계부에 직접 적어주세요:\n{text[:300]}')
            continue
        if j.get('skip'):
            done.append((it['number'], '결제 아님 — 무시'))
            continue
        when = _when(j, it['created_at'])
        if when.date() < LEDGER_FROM:
            done.append((it['number'], '가계부 시작(2027-01-01) 전 — 기록 안 함'))
            continue
        if _is_dup(ws, when, j['금액'], 59 if j.get('충전') else 600):
            done.append((it['number'], '중복 알림 — 무시'))
            continue
        _append(ws, when, j, text)
        done.append((it['number'], f"기록: {j.get('가게')} {j['금액']:,}원 ({j['분류']})"))
        n += 1
    if n or any('무시' not in m for _, m in done):
        for attempt in range(6):
            try:
                _charts(wb)
                wb.save(LEDGER_PATH)
                break
            except PermissionError:
                print(f'  [가계부] 엑셀 열려있음 — {attempt + 1}회 재시도')
                time.sleep(10)
        else:
            print('  [가계부] 저장 실패 — 이슈 유지, 다음에 재시도')
            return 0
    _st_save(st)
    for num, msg in done:
        try:
            trade_inbox._close(num, msg)
        except Exception as e:
            print(f'  [가계부] 이슈 #{num} 닫기 실패: {e}')
    if n:
        print(f'  [가계부] {n}건 기록')
    return n


def ensure_setup():
    """시트만 만들어 두기 (최초 1회)."""
    import openpyxl
    wb = openpyxl.load_workbook(LEDGER_PATH)
    if setup(wb):
        _charts(wb)
        wb.save(LEDGER_PATH)
        return True
    return False
