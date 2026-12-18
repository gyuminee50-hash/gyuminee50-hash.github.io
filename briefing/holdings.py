"""
현재 보유 종목 (메리츠 해외주식) — 투자일지 엑셀 메리츠_거래 시트에서 계산.
체결 알림이 자동 기록되므로 감시 대상도 자동으로 따라간다.
엑셀을 못 읽으면 config.yaml 의 holdings_watch 로 대체.
"""
import os, json
import openpyxl
import yaml

BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
import paths
EXCEL_PATH = paths.journal()
LEVERAGED  = {'SOXL', 'QLD', 'GGLL', 'TQQQ', 'UPRO', 'SSO', 'NVDL', 'TSLL', 'USD',
              'FNGU', 'TECL', 'SOXS', 'SQQQ', 'SPXL', 'LABU', 'CONL', 'MSTU'}


def get_holdings():
    """{ticker: {'name', 'qty', 'avg', 'fx', 'leveraged'}} — 보유수량 > 0 인 종목만.
    avg = 달러 평균단가, fx = 매입 당시 평균 환율 (원화 손익 = 메리츠 앱 기준 계산용)"""
    try:
        ws = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)['메리츠_거래']
        book = {}
        for row in ws.iter_rows(min_row=3, values_only=True):
            if not row or not row[2]:
                continue
            _, side, tk, name, price, qty = row[:6]
            fx = row[6] if len(row) > 6 and isinstance(row[6], (int, float)) and row[6] > 0 else 0
            tk, price, qty = str(tk).strip().upper(), float(price or 0), float(qty or 0)
            h = book.setdefault(tk, {'name': name or tk, 'qty': 0.0, 'cost': 0.0, 'krw': 0.0})
            if '매수' in str(side):
                h['cost'] += price * qty
                h['krw']  += price * qty * (fx or 0)
                h['qty']  += qty
            elif '매도' in str(side) and h['qty'] > 0:
                avg = h['cost'] / h['qty']           # 매도해도 평균단가는 유지
                avg_krw = h['krw'] / h['qty']
                h['qty']  = max(0.0, h['qty'] - qty)
                h['cost'] = avg * h['qty']
                h['krw']  = avg_krw * h['qty']
        out = {tk: {'name': h['name'], 'qty': h['qty'], 'avg': round(h['cost'] / h['qty'], 4),
                    'fx': round(h['krw'] / h['cost'], 2) if h['cost'] and h['krw'] else 0,
                    'leveraged': tk in LEVERAGED}
               for tk, h in book.items() if h['qty'] > 0}
        if out:
            return out
    except Exception as e:
        print(f'  [보유종목] 엑셀 읽기 실패 → config.yaml 사용: {e}')
    with open(os.path.join(BASE_DIR, 'config.yaml'), encoding='utf-8') as f:
        tickers = yaml.safe_load(f)['universe']['holdings_watch']
    return {t: {'name': t, 'qty': 0, 'avg': 0, 'fx': 0, 'leveraged': t in LEVERAGED} for t in tickers}


def get_tickers():
    return list(get_holdings())


if __name__ == '__main__':
    for tk, h in get_holdings().items():
        print(tk, h)


def portfolio_desc():
    """AI 프롬프트용 보유 종목 한 줄 설명 (투자일지 기준, 레버리지 표시)."""
    try:
        return ', '.join(f"{tk}({h['name'][:24]}{', 레버리지' if h['leveraged'] else ''})"
                         for tk, h in get_holdings().items())
    except Exception:
        return ', '.join(get_tickers())
