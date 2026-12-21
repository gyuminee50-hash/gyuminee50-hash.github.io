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

    if _bank_sheet(wb, Font, PatternFill, Alignment, navy, hdr_font):
        changed = True

    if DASH_SHEET in wb.sheetnames and wb[DASH_SHEET]['E28'].value != ACC_VER:
        _account_block(wb[DASH_SHEET], Font, PatternFill, Alignment, box, navy, yellow)
        changed = True

    if changed:
        # 대시보드 → 카드내역 → 계좌내역 순서로 맨 앞에
        order = [DASH_SHEET, CARD_SHEET, BANK_SHEET]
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
LEDGER_START = '2026,12,1'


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


# ── 계좌 / 카드 미결제 ──────────────────────────────────────────────
# 신용카드는 결제일에 계좌에서 한 번에 빠지므로:
#   계좌내역 시트 = KB스타뱅킹 입출금 알림이 한 줄씩 쌓임 (일시, 구분, 금액, 내용, 잔액, 분류)
#   현재 계좌잔액 = 계좌내역의 가장 최근 잔액 (수식)
#   카드 미결제액 = 신용카드로 쓴 돈 누계 − 계좌내역의 '카드대금' 출금 누계 (수식)
#   카드 쓰고 남은 최종잔액 = 계좌잔액 − 카드 미결제액
ACC_TITLE   = '🏦 계좌 / 카드'
ACC_VER     = '계좌내역 기준'          # B28 옆(E28) 표시 — 옛 버전(숫자 입력) 이면 수식으로 갈아끼움
BANK_SHEET  = '계좌내역'
BANK_HEADERS = ['일시', '구분', '금액', '내용', '잔액', '분류', '메모', '알림 원문']
BANK_CATS   = ['카카오페이 충전', '카드대금', '입금', '이체·기타']


def _bank_sheet(wb, Font, PatternFill, Alignment, navy, hdr_font):
    from openpyxl.worksheet.datavalidation import DataValidation
    if BANK_SHEET in wb.sheetnames:
        return False
    ws = wb.create_sheet(BANK_SHEET, 2)
    ws.append(BANK_HEADERS)
    for c, w in zip('ABCDEFGH', (17, 7, 12, 26, 13, 15, 18, 60)):
        ws.column_dimensions[c].width = w
    for cell in ws[1]:
        cell.font, cell.fill = hdr_font, PatternFill('solid', fgColor=navy)
        cell.alignment = Alignment(horizontal='center')
    ws.freeze_panes = 'A2'
    dv = DataValidation(type='list', formula1='"' + ','.join(BANK_CATS) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add('F2:F5000')
    dv2 = DataValidation(type='list', formula1='"입금,출금"', allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add('B2:B5000')
    return True


def _account_block(d, Font, PatternFill, Alignment, box, navy, yellow):
    K, B = f"'{CARD_SHEET}'", f"'{BANK_SHEET}'"
    A, F = f'{B}!$A$2:$A$5000', f'{B}!$E$2:$E$5000'
    period = f'{B}!$A:$A,">="&$C$6,{B}!$A:$A,"<"&($E$6+1)'
    for r in range(28, 37):
        for c in 'BCDEF':
            d[f'{c}{r}'].value = None
            d[f'{c}{r}'].fill = PatternFill(fill_type=None)
    d['B28'] = ACC_TITLE
    d['B28'].font = Font(size=13, bold=True, color=navy)
    d['E28'] = ACC_VER
    rows = [
        (29, '현재 계좌잔액',   f'=IFERROR(LOOKUP(2,1/({A}=MAX({A})),{F}),0)', '#,##0"원"'),
        (30, '잔액 기준',       f'=IF(MAX({A})=0,"",MAX({A}))', 'm"/"d h:mm'),
        (31, '카드 미결제액',
             f'=SUMIFS({K}!$D:$D,{K}!$F:$F,"<>카카오페이",{K}!$A:$A,"<>")-C33', '#,##0"원"'),
        (32, '카드 쓰고 남은 최종잔액', '=C29-C31', '#,##0"원";[Red]-#,##0"원"'),
        (33, '카드대금 출금 누계', f'=SUMIFS({B}!$C:$C,{B}!$F:$F,"카드대금",{B}!$B:$B,"출금")', '#,##0"원"'),
        (34, '이번 기간 입금',  f'=SUMIFS({B}!$C:$C,{B}!$B:$B,"입금",{period})', '#,##0"원"'),
        (35, '이번 기간 출금',  f'=SUMIFS({B}!$C:$C,{B}!$B:$B,"출금",{period})', '#,##0"원"'),
    ]
    for r, label, val, fmt in rows:
        d[f'B{r}'], d[f'C{r}'] = label, val
        d[f'B{r}'].font = Font(bold=True, color='404040')
        d[f'C{r}'].number_format = fmt
        d[f'C{r}'].alignment = Alignment(horizontal='right')
        d[f'B{r}'].border = d[f'C{r}'].border = box
    d['C32'].font = Font(size=14, bold=True, color=navy)
    notes = {'E28': '모든 값은 계좌내역 시트에서 계산',
             'E29': '← KB 알림의 마지막 잔액', 'E31': '← 신용카드로 쓰고 아직 안 빠진 돈',
             'E33': "← 계좌내역 분류 '카드대금' 합계", 'E34': '← 월급·용돈 등 들어온 돈'}
    for c, t in notes.items():
        d[c] = t
        d[c].font = Font(italic=True, color='808080', size=9)


def _bank_event(text):
    """KB스타뱅킹 입출금 알림 → dict / 아니면 None."""
    b = re.search(r'잔액\s*([\d,]+)', text)
    kind = re.search(r'(입금|출금)\s*([\d,]+)\s*원', text)
    if not b or not kind:
        return None
    t = re.search(r'(\d{1,2})/(\d{1,2})\s+(\d{1,2}):(\d{2})', text)
    desc = re.search(r'\*+\d+\s+(.+?)\s+[\d,]+\s*잔액', text)
    desc = desc[1].strip() if desc else ''
    if kind[1] == '입금':
        cat = '입금'
    elif '카카오' in text:
        cat = '카카오페이 충전'
    elif '카드' in desc or ('카드' in text and '카카오' not in text):
        cat = '카드대금'
    else:
        cat = '이체·기타'
    return {'구분': kind[1], '금액': int(kind[2].replace(',', '')), '잔액': int(b[1].replace(',', '')),
            '내용': desc, '분류': cat, 'when': tuple(int(x) for x in t.groups()) if t else None}


def _log_bank(wb, ev, text, created_at):
    """계좌내역에 한 줄 추가 (같은 시각·금액·잔액이면 중복으로 보고 건너뜀). 추가했으면 True."""
    now = datetime.datetime.fromisoformat(created_at.replace('Z', '+00:00')).astimezone(KST).replace(tzinfo=None)
    when = now.replace(second=0, microsecond=0)
    if ev['when']:
        mo, dd, hh, mi = ev['when']
        try:
            when = datetime.datetime(now.year - (1 if mo > now.month else 0), mo, dd, hh, mi)
        except ValueError:
            pass
    ws = wb[BANK_SHEET]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == when and row[2] == ev['금액'] and row[4] == ev['잔액']:
            return False
    r = ws.max_row + 1
    while r > 2 and ws.cell(r - 1, 1).value is None:
        r -= 1
    for c, v in enumerate([when, ev['구분'], ev['금액'], ev['내용'], ev['잔액'], ev['분류'], '',
                           text.replace('\n', ' ')[:300]], 1):
        ws.cell(r, c, v)
    ws.cell(r, 1).number_format = 'yyyy-mm-dd hh:mm'
    ws.cell(r, 3).number_format = ws.cell(r, 5).number_format = '#,##0'
    return True


# ── 알림 해석 ───────────────────────────────────────────────────────
_PROMPT = """아래는 한국 카드/간편결제 앱의 휴대폰 알림이다. JSON 하나만 출력 (설명 금지).
{{"종류":"승인|취소|무시","금액":정수(원),"가게":"가맹점명","결제수단":"하나카드|KB국민카드|카카오페이|기타","월":정수,"일":정수,"시":정수,"분":정수,"분류":"{cats}"}}
- 결제 승인이 아니면(광고, 누적금액 안내, 결제예정 안내, 포인트, 입금) 종류는 "무시".
- 금액은 이번 결제 금액 (누적/잔여 한도 금액 아님). 날짜·시간이 알림에 없으면 null.
- 분류는 가게 이름으로 추정 (편의점 간식/음료는 카페·간식, 마트 장보기는 식비, 주점·이자카야는 술·모임).
알림:
{text}"""


def _kakao_charge(text):
    """KB스타뱅킹 '출금 … 카카오페이 FBS출금 10,000' = 카카오페이 자동충전 → 그만큼 쓴 걸로 기록.
    카카오페이는 결제 알림이 따로 안 와서 충전액을 지출로 본다 (충전 단위 1만원이라 시차만 조금 있음).
    카카오페이가 아닌 은행 출금(이체 등)은 지출 아님 → 무시."""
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


def parse_payment(text):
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


def _normalize(ws, j):
    pay = j.get('결제수단') or ''
    j['결제수단'] = ('카카오페이' if '카카오' in pay else '하나카드' if '하나' in pay
                   else 'KB국민카드' if ('KB' in pay.upper() or '국민' in pay) else pay or '기타')
    # 같은 가게를 전에 기록한 분류가 있으면 그걸 따름 (엑셀에서 고친 분류가 학습됨)
    shop = re.sub(r'\s', '', j.get('가게') or '')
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
            j.get('결제수단', ''), '취소' if j['금액'] < 0 else ('자동충전(=사용 추정)' if j.get('충전') else ''), text.replace('\n', ' ')[:300]]
    for c, v in enumerate(vals, 1):
        ws.cell(r, c, v)
    ws.cell(r, 1).number_format = 'yyyy-mm-dd'
    ws.cell(r, 4).number_format = '#,##0;[Red]-#,##0'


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
    done, n = [], 0
    for it in issues:
        text = (it.get('body') or '').strip()
        ev = _bank_event(text)
        if ev:
            added = _log_bank(wb, ev, text, it['created_at'])
            if ev['분류'] != '카카오페이 충전':       # 충전만 지출(카드내역)에도 기록
                done.append((it['number'], f"계좌내역 {'기록' if added else '중복'}: "
                                           f"{ev['구분']} {ev['금액']:,}원 ({ev['분류']}) 잔액 {ev['잔액']:,}원"))
                continue
        try:
            j = parse_payment(text)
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
        if _is_dup(ws, when, j['금액'], 59 if j.get('충전') else 600):
            done.append((it['number'], '중복 알림 — 무시'))
            continue
        _append(ws, when, j, text)
        done.append((it['number'], f"기록: {j.get('가게')} {j['금액']:,}원 ({j['분류']})"))
        n += 1
    if n or any('무시' not in m for _, m in done):
        for attempt in range(6):
            try:
                wb.save(LEDGER_PATH)
                break
            except PermissionError:
                print(f'  [가계부] 엑셀 열려있음 — {attempt + 1}회 재시도')
                time.sleep(10)
        else:
            print('  [가계부] 저장 실패 — 이슈 유지, 다음에 재시도')
            return 0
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
        wb.save(LEDGER_PATH)
        return True
    return False
