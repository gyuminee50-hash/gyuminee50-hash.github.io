"""
투자원금 기준 수익률 (투자일지 '투자원금' 시트)

- A~D열: 계좌에 넣은 돈 기록 (시작잔고 + 메리츠 입금 - 출금)
- E열: 같은 돈의 달러 금액. 메리츠 예수금은 달러로 들고 있으므로 예수금은 달러로 계산하고
  원화는 현재 환율로 환산해서 보여준다 (메리츠 앱 '외화추정예수금'과 같은 방식).
  입금 행의 E열이 비어 있으면 기록 시점 환율로 한 번 채우고 그 뒤로는 고정.
- 수익률은 예수금을 뺀 '실제 투자 중인 돈' 기준 (update() 설명 참고), 예수금은 따로 표시
입금/출금 행은 메리츠 알림으로 자동 추가되고, 직접 적어도 된다 (C열 금액, 출금은 음수).
"""
import re, datetime

SHEET = '투자원금'
TRADES = '메리츠_거래'


def _trade_rows(wb):
    ws = wb[TRADES]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[2] or row[1] not in ('매수', '매도'):
            continue
        try:
            yield row[1], str(row[2]).strip().upper(), float(row[4]), float(row[5]), float(row[6] or 0)
        except (TypeError, ValueError):
            continue


def setup(wb):
    from openpyxl.styles import Font, PatternFill, Alignment
    if SHEET in wb.sheetnames:
        return False
    ws = wb.create_sheet(SHEET)
    ws.append(['날짜', '구분', '금액(원)', '메모'])
    start = sum(q * p * r * (1 if s == '매수' else -1) for s, _, p, q, r in _trade_rows(wb))
    ws.append([datetime.date(2026, 12, 16), '시작잔고', round(start), '12/16 보유분 매입원가(매입 당시 환율) — 실제 넣은 돈과 다르면 고쳐도 됨'])
    for c, w in zip('ABCDEFG', (12, 10, 14, 50, 3, 18, 16)):
        ws.column_dimensions[c].width = w
    for cell in ws[1]:
        cell.font, cell.fill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor='1F3864')
        cell.alignment = Alignment(horizontal='center')
    ws['A2'].number_format = 'yyyy-mm-dd'
    ws['C2'].number_format = '#,##0'
    ws.freeze_panes = 'A2'
    return True


def add(wb, kind, amount, memo, when=None):
    ws = wb[SHEET]
    r = ws.max_row + 1
    ws.cell(r, 1, when or datetime.date.today()).number_format = 'yyyy-mm-dd'
    ws.cell(r, 2, kind)
    ws.cell(r, 3, amount).number_format = '#,##0;[Red]-#,##0'
    ws.cell(r, 4, memo)


def parse_cash(text):
    """메리츠 입출금 알림 → (구분, 금액). 배당·환전·이자는 원금 아님 → None."""
    if re.search(r'배당|환전|이자|체결|주문', text):
        return None
    kind = '입금' if '입금' in text else '출금' if '출금' in text else None
    m = re.search(r'([\d,]{3,})\s*원', text)
    if not kind or not m:
        return None
    amt = int(m.group(1).replace(',', ''))
    return kind, (amt if kind == '입금' else -amt)


def update(wb, prices, rate):
    """매시간 process_all 에서 호출 — 요약 칸(F~G) 갱신.
    수익률은 '실제로 주식에 들어간 돈' 기준 (예수금은 따로 표시, 수익률 계산에서 제외).
      보유 수익률 = (평가액 - 보유분 매입원가) / 보유분 매입원가   ← 메리츠 앱 평가수익률과 같은 개념(원화)
      실현손익   = 매도할 때마다 (매도가 - 평균 매입원가) × 수량 누적
      예수금     = 달러 기준: 입금($) - 매수($) + 매도($), 원화는 현재 환율로 환산 (수수료 무시)"""
    from openpyxl.styles import Font
    setup(wb)
    ws = wb[SHEET]
    ws['E1'].value = '달러($)'
    ws.column_dimensions['E'].width = 12
    start_usd = sum(float(r[4] or 0) * float(r[5] or 0)                  # 12/16 잔고기준 시작분 (달러 원가)
                    for r in wb[TRADES].iter_rows(min_row=3, values_only=True)
                    if r and r[1] == '매수' and '잔고기준' in str(r[7] or ''))
    cash_in_usd = 0.0
    for row in ws.iter_rows(min_row=2, max_col=5):
        kind, krw, usd = row[1].value, row[2].value, row[4]
        if not isinstance(krw, (int, float)):
            continue
        if usd.value is None:                                            # 처음 보는 행: 달러 금액 고정
            usd.value = round(start_usd, 2) if kind == '시작잔고' else round(krw / rate, 2)
            usd.number_format = '#,##0.00;[Red]-#,##0.00'
        cash_in_usd += float(usd.value)
    pos = {}                      # tk -> [수량, 원화 매입원가 합]
    realized = buys_usd = sells_usd = 0.0
    for s_, tk, p, q, r in _trade_rows(wb):
        qty, cost = pos.get(tk, [0.0, 0.0])
        if s_ == '매수':
            pos[tk] = [qty + q, cost + q * p * r]
            buys_usd += q * p
        else:
            avg = cost / qty if qty else 0
            sold = min(q, qty)
            realized += sold * (p * (r or rate) - avg)
            pos[tk] = [qty - sold, cost - sold * avg]
            sells_usd += q * p
    held_cost = sum(c for q, c in pos.values() if q > 0)
    value = sum(q * float(prices.get(tk) or 0) * rate for tk, (q, c) in pos.items() if q > 0)
    cash_usd = cash_in_usd - buys_usd + sells_usd
    cash = cash_usd * rate
    unreal = value - held_cost
    rows = [('투자 중인 원금', held_cost), ('주식 평가액', value),
            ('평가손익', unreal), ('보유 수익률', unreal / held_cost if held_cost else 0),
            ('실현손익(누적)', realized),
            ('총 투자손익', unreal + realized),
            ('예수금($)', cash_usd), ('예수금(원 환산)', cash), ('계좌 총액', value + cash),
            ('환율', rate), ('갱신', datetime.datetime.now().strftime('%m/%d %H:%M'))]
    for i in range(2, 14):                               # 예전 요약 지우기
        ws.cell(i, 6).value = ws.cell(i, 7).value = None
    for i, (label, v) in enumerate(rows, start=2):
        ws.cell(i, 6, label).font = Font(bold=True)
        c = ws.cell(i, 7, v if not isinstance(v, float) else round(v, 4 if '률' in label else 1 if label == '환율' else 2 if '($)' in label else 0))
        c.number_format = ('0.00%' if '률' in label else '#,##0.0' if label == '환율'
                           else '@' if label == '갱신' else '$#,##0.00' if '($)' in label else '#,##0;[Red]-#,##0')
        c.font = Font(bold=label in ('보유 수익률', '총 투자손익'), size=12 if label in ('보유 수익률', '총 투자손익') else 11)
