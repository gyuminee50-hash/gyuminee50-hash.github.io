"""
시세 공통 모듈 — 메리츠 앱과 같은 기준으로 평가하기 위함.

latest_prices(): 프리마켓·애프터마켓까지 포함한 '가장 최근 체결가'.
  메리츠 앱도 장 밖에서는 시간외 가격으로 평가금액을 보여준다
  (예: 실적 발표 뒤 애프터에서 빠지면 앱 평가액도 바로 빠짐).
usd_krw(): 최신 원/달러 환율.
"""
import yfinance as yf


def _close(df, t):
    """group_by='ticker' 결과에서 종목 종가. 한 종목만 받아도 최신 yfinance 는 (티커, 항목) 2단 열이라 둘 다 처리."""
    try:
        return df[t]['Close'].dropna()
    except Exception:
        return df['Close'].dropna()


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
                col = _close(raw, t)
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
                    out[t] = round(float(_close(d, t).iloc[-1]), 4)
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


def base_rate(trade_date, default=None):
    """메리츠가 매입환율로 쓰는 '매매기준율' 추정치.
    매매기준율 = 전 영업일 서울 외환시장(09:00~15:30 KST) 거래 평균 → 그날 하루 고정.
    (12/21 IEMG 매수: 메리츠 역산 1,340.93 ↔ 12/18 서울 시간대 평균 1,341.31)
    공휴일은 고려 안 함. 데이터가 없으면 default(없으면 현재 환율)."""
    import datetime as dt
    try:
        d = trade_date if isinstance(trade_date, dt.date) else dt.date.fromisoformat(str(trade_date)[:10])
        prev = d - dt.timedelta(days=1)
        while prev.weekday() >= 5:
            prev -= dt.timedelta(days=1)
        h = yf.Ticker('USDKRW=X').history(start=prev, end=prev + dt.timedelta(days=1), interval='15m')['Close'].dropna()
        if h.index.tz is not None:
            h = h.tz_convert('UTC')
        s = h.between_time('00:00', '06:30')
        if len(s) >= 8:
            return round(float(s.mean()), 2)
    except Exception:
        pass
    return default if default is not None else usd_krw()


_MERITZ_RATE = {}


def meritz_rate():
    """메리츠 앱이 평가금액·매입환율에 쓰는 오늘의 매매기준율 (하루 고정, 날짜별 캐시).
    12/21 검증: 앱 평가금액 ÷ 앱 현재가 합계 = 1,340.95 ↔ 추정 1,341.31."""
    import datetime as dt
    today = (dt.datetime.utcnow() + dt.timedelta(hours=9)).date()
    if today not in _MERITZ_RATE:
        r = base_rate(today, default=0)
        if not r:
            return usd_krw()
        _MERITZ_RATE[today] = r
    return _MERITZ_RATE[today]
