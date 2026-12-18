"""
시세 공통 모듈 — 메리츠 앱과 같은 기준으로 평가하기 위함.

latest_prices(): 프리마켓·애프터마켓까지 포함한 '가장 최근 체결가'.
  메리츠 앱도 장 밖에서는 시간외 가격으로 평가금액을 보여준다
  (예: 실적 발표 뒤 애프터에서 빠지면 앱 평가액도 바로 빠짐).
usd_krw(): 최신 원/달러 환율.
"""
import yfinance as yf


def latest_prices(tickers):
    """{ticker: 최근 체결가(시간외 포함)}. 실패한 종목은 일봉 종가로 대체."""
    tickers = list(dict.fromkeys(tickers))
    out = {}
    if not tickers:
        return out
    try:
        raw = yf.download(tickers, period='5d', interval='5m', prepost=True, group_by='ticker',
                          auto_adjust=True, progress=False, threads=True)
        for t in tickers:
            try:
                col = (raw[t] if len(tickers) > 1 else raw)['Close'].dropna()
                if len(col):
                    out[t] = round(float(col.iloc[-1]), 4)
            except Exception:
                pass
    except Exception:
        pass
    missing = [t for t in tickers if not out.get(t)]
    if missing:
        try:
            d = yf.download(missing, period='5d', progress=False, auto_adjust=True, group_by='ticker')
            for t in missing:
                try:
                    out[t] = round(float((d[t] if len(missing) > 1 else d)['Close'].dropna().iloc[-1]), 4)
                except Exception:
                    out[t] = 0.0
        except Exception:
            for t in missing:
                out[t] = 0.0
    return out


def usd_krw(default=1380.0):
    for kw in ({'period': '1d', 'interval': '5m'}, {'period': '5d'}):
        try:
            h = yf.Ticker('USDKRW=X').history(**kw)['Close'].dropna()
            if len(h):
                return round(float(h.iloc[-1]), 1)
        except Exception:
            pass
    return default
