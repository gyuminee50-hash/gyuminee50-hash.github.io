"""
시장 이상 거래량 스캐너 — 고위험 신호 포착
기준: 거래량 3x 초과 + 주가 5% 이상 급등락
대상: S&P 500 전종목 (Wikipedia 자동 갱신, ETF 제외)
주 1~2개 수준의 진짜 신호만 전송 / 미국 장 중 매 시간 실행
"""
import json, os, sys, requests, sqlite3
from datetime import datetime, timezone, timedelta, date

import pandas as pd
import yfinance as yf
import groq_client

BASE_DIR       = os.path.dirname(os.path.abspath(__file__))
LOG_FILE       = os.path.join(BASE_DIR, 'scanner_log.json')
UNIVERSE_CACHE = os.path.join(BASE_DIR, 'sp500_cache.json')

with open(os.path.join(BASE_DIR, 'config.json'), 'r', encoding='utf-8') as f:
    _cfg = json.load(f)

def _log_signal_db(ticker, price_chg, vol_ratio, price, headline, signal_info, bench_price=None):
    """signals 테이블에 이상거래량 신호 기록."""
    try:
        from db_setup import DB_PATH, init_db
        if not os.path.exists(DB_PATH):
            init_db()
        conn = sqlite3.connect(DB_PATH)
        reasoning = signal_info.get('판단', '') if signal_info else ''
        headline_str = signal_info.get('신호내용', f'{ticker} {price_chg:+.1f}%') if signal_info else f'{ticker} {price_chg:+.1f}%'
        conn.execute(
            """INSERT INTO signals
               (flagged_at,ticker,market,signal_type,headline,source,reasoning,rubric_score,groq_model,price_at_flag,benchmark,bench_at_flag)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
            # 미국 동부시간으로 기록 (한국 새벽 신호가 다음날로 찍혀 채점이 하루 밀리던 문제)
            (_now_et().isoformat(timespec='seconds'), ticker, 'US', '급락A급' if price_chg < 0 else '급등',
             headline_str, 'VolumeScanner', reasoning, None,
             groq_client.MODEL, price, 'SPY', bench_price)
        )
        conn.commit()
        conn.close()
    except Exception as e:
        print(f'  [스캐너 DB 로깅 오류] {e}')


# ── 스캔 유니버스: S&P 500 + 나스닥 100 (당일 캐시) ──────────────────
_NDX100_FALLBACK = [
    'AAPL','MSFT','NVDA','AMZN','META','GOOGL','GOOG','TSLA','AVGO','COST',
    'NFLX','ASML','AMD','INTC','QCOM','INTU','AMAT','CSCO','TXN','MRVL',
    'ADBE','MU','LRCX','PANW','KLAC','ADI','SNPS','CDNS','MELI','ISRG',
    'REGN','GILD','VRTX','MDLZ','BKNG','ADP','SBUX','PYPL','ABNB','CRWD',
    'DXCM','BIIB','IDXX','EA','FAST','GEHC','ODFL','CSGP','ON','TEAM',
    'DLTR','VRSK','ANSS','ZS','PCAR','ROST','CPRT','NXPI','MNST','FTNT',
    'MCHP','SIRI','ILMN','WBD','PARA','DDOG','SGEN','LCID','WDAY','OKTA',
]

_SP500_FALLBACK = [
    'AAPL','MSFT','NVDA','AMZN','GOOGL','META','TSLA','AVGO','BRK-B',
    'JPM','V','MA','LLY','XOM','UNH','JNJ','PG','HD','MRK','ABBV',
    'TSM','MU','INTC','AMD','QCOM','ARM','AMAT','LRCX','KLAC','MRVL',
    'GS','BAC','MS','WFC','AXP','BLK','C','SCHW','COF','USB',
    'CVX','COP','NEE','SLB','OXY','PSX','MPC','VLO','EOG','PXD',
    'WMT','COST','TGT','HD','LOW','NKE','MCD','SBUX','TJX','ROST',
    'NFLX','DIS','CMCSA','T','VZ','CHTR','EA','TTWO','WBD',
    'CAT','HON','DE','RTX','LMT','GE','UPS','BA','MMM','EMR',
    'CRM','NOW','ADBE','ORCL','INTU','SNOW','PLTR','UBER','COIN',
]


def get_universe():
    """S&P 500 + 나스닥 100 합집합 (중복 제거). 당일 캐시 사용."""
    today = date.today().isoformat()
    try:
        with open(UNIVERSE_CACHE, 'r') as f:
            cache = json.load(f)
        if cache.get('date') == today:
            return cache['tickers']
    except Exception:
        pass

    tickers = set()

    # S&P 500
    try:
        import io
        html = requests.get('https://en.wikipedia.org/wiki/List_of_S%26P_500_companies',
                            headers={'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) GMCapitalBot/1.0'},
                            timeout=20).text
        df = pd.read_html(io.StringIO(html))[0]
        sp500 = df['Symbol'].str.replace('.', '-', regex=False).tolist()
        tickers.update(sp500)
        print(f'  S&P 500: {len(sp500)}개')
    except Exception as e:
        print(f'  [S&P500 오류] {e} → fallback 사용')
        tickers.update(_SP500_FALLBACK)

    # 나스닥 100
    try:
        import io
        tables = pd.read_html(io.StringIO(requests.get('https://en.wikipedia.org/wiki/Nasdaq-100',
                              headers={'User-Agent': 'Mozilla/5.0 GMCapitalBot/1.0'}, timeout=20).text))
        ndx_df = next(t for t in tables if 'Ticker' in t.columns or 'Symbol' in t.columns)
        col = 'Ticker' if 'Ticker' in ndx_df.columns else 'Symbol'
        ndx100 = ndx_df[col].str.replace('.', '-', regex=False).tolist()
        tickers.update(ndx100)
        print(f'  나스닥 100: {len(ndx100)}개')
    except Exception as e:
        print(f'  [나스닥100 오류] {e} → fallback 사용')
        tickers.update(_NDX100_FALLBACK)

    result = sorted(tickers)
    with open(UNIVERSE_CACHE, 'w') as f:
        json.dump({'date': today, 'tickers': result}, f)
    print(f'  유니버스 확정: {len(result)}개 (S&P500 + 나스닥100 합산)')
    return result

# ── 알림 중복 방지 로그 ──────────────────────────────────────────────
def _load_log():
    today = _now_et().date().isoformat()   # 미국 거래일 기준 (한국 자정에 리셋되면 장중 중복 알림)
    try:
        with open(LOG_FILE, 'r', encoding='utf-8') as f:
            log = json.load(f)
        if log.get('date') != today:
            return {'date': today, 'alerted': [], 'drops_sent': 0}
        log.setdefault('drops_sent', 0)
        return log
    except Exception:
        return {'date': today, 'alerted': [], 'drops_sent': 0}

def _save_log(log):
    with open(LOG_FILE, 'w', encoding='utf-8') as f:
        json.dump(log, f)

# ── 유틸 ────────────────────────────────────────────────────────────
def _now_et():
    """현재 미국 동부시간 (서머타임 자동)."""
    from zoneinfo import ZoneInfo
    return datetime.now(ZoneInfo('America/New_York'))


def _minutes_since_open(et=None):
    et = et or _now_et()
    return (et.hour * 60 + et.minute) - (9 * 60 + 30)


def _is_market_hours():
    """정규장 09:30~16:00 ET (예전엔 09:00부터라 장 시작 전 어제 데이터로 신호가 나갔음)."""
    et = _now_et()
    return et.weekday() < 5 and 0 <= _minutes_since_open(et) < 390


def _expected_vol_fraction(minutes):
    """장 시작 후 경과 시간 대비 하루 거래량 중 보통 쌓이는 비율 (장 초반 거래 몰림 감안)."""
    frac = min(max(minutes, 15), 390) / 390
    return frac ** 0.75

def send_telegram(text):
    token   = _cfg['telegram_token']
    chat_id = _cfg['telegram_chat_id']
    url     = f'https://api.telegram.org/bot{token}/sendMessage'
    requests.post(url,
        json={'chat_id': chat_id, 'text': text, 'parse_mode': 'HTML'},
        timeout=15)

# ── 종목 뉴스 수집 + Groq 선행신호 판단 ────────────────────────────────
import xml.etree.ElementTree as _ET

def _fetch_ticker_news(ticker, max_items=4):
    """Google News RSS → 종목 최신 헤드라인"""
    url = (f'https://news.google.com/rss/search?q={ticker}+stock'
           f'&hl=en-US&gl=US&ceid=US:en')
    try:
        resp  = requests.get(url, timeout=8, headers={'User-Agent': 'Mozilla/5.0'})
        items = _ET.fromstring(resp.content).findall('.//item')
        return ' / '.join(
            it.find('title').text.strip() for it in items[:max_items]
            if it.find('title') is not None
        )
    except Exception:
        return ''

_DROP_CHECK_PROMPT = """\
종목: {ticker}
오늘 {chg:+.1f}% 급락, 거래량 평소의 {vol:.1f}배
최신 뉴스 헤드라인: {news}

이 급락의 성격을 판단하라.
아래 형식으로만 응답. 다른 텍스트 없이:

급락성격: 일시적 / 구조적 / 불명확
매수판단: 강매수검토 / 매수검토 / 모니터링 / 회피
이유: (30자 이내)
뉴스출처: (있을 때만)

원칙:
- 일시적: 단기 이슈·과매도·비펀더멘털 원인 → 강매수검토/매수검토
- 불명확: 원인 파악 어려움 → 모니터링
- 구조적: 비즈니스 훼손·규제·재무위험 → 회피
- 확신 없으면 불명확 + 모니터링"""

_SURGE_CHECK_PROMPT = """\
종목: {ticker}
오늘 {chg:+.1f}% 급등, 거래량 평소의 {vol:.1f}배
최신 뉴스 헤드라인: {news}

이 급등에 "시장에 아직 미반영된 선행신호"가 있는가?
아래 형식으로만 응답. 다른 텍스트 없이:

선행신호: 있음 / 없음
신호내용: (있을 때만 — 30자 이내)
뉴스출처: (있을 때만)
판단: 한 줄

원칙: 확신 없으면 없음. 0건 정상."""

def _groq_signal_check(ticker, price_chg, vol_ratio):
    """Groq 판단 요청. 급락: 매수 판단, 급등: 선행신호 판단. (has_signal, info_dict) 반환."""
    news = _fetch_ticker_news(ticker)
    if not news:
        return price_chg < 0, {'_type': 'drop'} if price_chg < 0 else {}   # 급락은 뉴스 없어도 신호
    try:
        if price_chg < 0:
            raw = groq_client.call(
                _DROP_CHECK_PROMPT.format(ticker=ticker, chg=price_chg, vol=vol_ratio, news=news),
                max_tokens=180, temperature=0.2,
            )
            lines = {l.split(':')[0].strip(): ':'.join(l.split(':')[1:]).strip()
                     for l in raw.strip().splitlines() if ':' in l}
            lines['_type'] = 'drop'
            # 급락은 AI 판단과 무관하게 항상 신호 (AI 판단은 참고 근거로만 표시)
            return True, lines
        else:
            raw = groq_client.call(
                _SURGE_CHECK_PROMPT.format(ticker=ticker, chg=price_chg, vol=vol_ratio, news=news),
                max_tokens=180, temperature=0.2,
            )
            lines = {l.split(':')[0].strip(): ':'.join(l.split(':')[1:]).strip()
                     for l in raw.strip().splitlines() if ':' in l}
            lines['_type'] = 'surge'
            has = '있음' in lines.get('선행신호', '없음')
            return has, lines
    except Exception as e:
        print(f'    [Groq 판단 오류 {ticker}] {e}')
        return price_chg < 0, {'_type': 'drop'} if price_chg < 0 else {}


# ── 스캔 핵심 로직 ───────────────────────────────────────────────────
def scan_universe(vol_threshold=2.0, price_threshold=3.0):
    """
    거래량 2x 이상 + 주가 3% 이상 + Groq 선행신호 있음 (AND 3가지 동시 충족)
    0건도 정상 — GM Capital 핵심 철학
    """
    _log = _load_log()
    already_alerted = _log['alerted']
    drop_slots = max(0, MAX_DROPS_PER_DAY - _log['drops_sent'])
    universe = get_universe()
    et_now   = _now_et()
    vol_frac = _expected_vol_fraction(_minutes_since_open(et_now))

    print(f'  [{datetime.now().strftime("%H:%M")}] S&P500 {len(universe)}개 종목 스캔 중... '
          f'(ET {et_now:%m/%d %H:%M}, 거래량 보정 {vol_frac:.0%})')
    try:
        raw = yf.download(
            universe + ['SPY'],
            period='1y',   # 200일선 계산용
            interval='1d',
            group_by='ticker',
            auto_adjust=True,
            progress=False,
            threads=True,
        )
    except Exception as e:
        print(f'  [다운로드 오류] {e}')
        return []

    spy_chg = spy_px = None
    try:
        spy = raw['SPY'].dropna()
        spy_px = float(spy['Close'].iloc[-1])
        if spy.index[-1].date() == et_now.date():
            spy_chg = float(spy['Close'].iloc[-1] / spy['Close'].iloc[-2] - 1) * 100
    except Exception:
        pass

    signals = []
    for ticker in universe:
        if ticker in already_alerted:
            continue  # 오늘 이미 알린 종목 skip
        try:
            if ticker not in raw.columns.get_level_values(0):
                continue
            df = raw[ticker].dropna()
            if len(df) < 6:
                continue
            # 마지막 봉이 '오늘(ET)' 것이 아니면 지난 거래일 데이터 → 신호로 쓰지 않음
            if df.index[-1].date() != et_now.date():
                continue

            avg_vol    = df['Volume'].iloc[:-1].tail(20).mean()
            today_vol  = df['Volume'].iloc[-1]
            if avg_vol < 500_000 or today_vol == 0:  # 소형주 제외
                continue

            # 장중엔 거래량이 덜 쌓였으므로 '지금 시각까지 보통 쌓이는 양' 대비로 비교
            vol_ratio  = today_vol / (avg_vol * vol_frac)
            prev_close = df['Close'].iloc[-2]
            today_close= df['Close'].iloc[-1]
            price_chg  = (today_close - prev_close) / prev_close * 100

            if vol_ratio >= vol_threshold and abs(price_chg) >= price_threshold:
                if price_chg < 0:
                    ok, why = _drop_gate(df, spy_chg)
                    if not ok or drop_slots == 0:
                        print(f'    [{ticker}] {price_chg:+.1f}% 급락 — A급 아님 ({why if not ok else "오늘 한도 소진"})')
                        continue
                print(f'    [{ticker}] {price_chg:+.1f}% / {vol_ratio:.1f}x → Groq 선행신호 판단 중...')
                has_signal, signal_info = _groq_signal_check(ticker, price_chg, vol_ratio)
                if has_signal:
                    signals.append({
                        'ticker':      ticker,
                        'price_chg':   round(price_chg, 2),
                        'vol_ratio':   round(vol_ratio, 1),
                        'today_vol':   int(today_vol),
                        'price':       round(today_close, 2),
                        'prev_close':  round(float(prev_close), 2),
                        'as_of_et':    et_now.strftime('%m/%d %H:%M'),
                        'zones':       _buy_zones(df, float(today_close)) if price_chg < 0 else None,
                        'evidence':    _drop_evidence(df, spy_chg) if price_chg < 0 else [],
                        'dd60':        _dd60(df),
                        'strength':    vol_ratio * abs(price_chg),
                        'signal_info': signal_info,
                    })
                    _log_signal_db(ticker, price_chg, vol_ratio,
                                   round(today_close, 2), None, signal_info, spy_px)
                else:
                    print(f'    [{ticker}] Groq 선행신호 없음 — 제외')
        except Exception:
            continue

    signals.sort(key=lambda x: x['strength'], reverse=True)
    # 급락(매수 진입)은 하루 최대 MAX_DROPS_PER_DAY개 — 고점 대비 많이 빠진 순 (백테스트상 하루 1개 고를 때 최선)
    drops  = sorted([x for x in signals if x['price_chg'] < 0], key=lambda x: x['dd60'])[:drop_slots]
    surges = [x for x in signals if x['price_chg'] >= 0][:2]  # 급등 = 참고 정보
    return drops + surges


# ── 급락 A급 기준 (S&P500+나스닥100 477종목 2년 백테스트, 급락 2,608건) ─────
# 급락 전체 20일후 +2.4%/승률 57%  →  A급 하루 2개(고점대비 낙폭순) +7.3%/67%, 약 49일(월 2일꼴)
# 2025년 4월 관세 폭락 제외해도 A급 하루 2개 +5.1%/63% (전체 +1.3%/54%) — 특정 사건 덕만은 아님.
MAX_DROPS_PER_DAY = 2
SPY_DROP_GATE = -1.0

def _prev5(df):
    return float(df['Close'].iloc[-2] / df['Close'].iloc[-7] - 1) * 100

def _below200(df):
    c = df['Close']
    return len(c) >= 200 and float(c.iloc[-1]) < float(c.tail(200).mean())

def _dd60(df):
    return float(df['Close'].iloc[-1] / df['High'].iloc[:-1].tail(60).max() - 1) * 100

def _drop_gate(df, spy_chg):
    if spy_chg is None:
        return False, '시장 데이터 없음'
    if spy_chg > SPY_DROP_GATE:
        return False, f'시장 {spy_chg:+.1f}% — 개별 하락'
    if not (_prev5(df) < -3 or _below200(df)):
        return False, '이미 약세 아님'
    return True, ''

def _drop_evidence(df, spy_chg):
    ev = [f'✅ 시장 동반 하락 (S&P {spy_chg:+.1f}%)']
    p5 = _prev5(df)
    if p5 < -3:
        ev.append(f'✅ 직전 5일도 {p5:.1f}% 약세 후 투매')
    if _below200(df):
        ev.append('✅ 200일선 아래 (충분히 눌린 상태)')
    ev.append(f'• 60일 고점 대비 {_dd60(df):.0f}%')
    ev.append('📊 과거 같은 조건: 20일후 평균 +7%, 승률 67% (25년 4월 폭락 제외 시 +5%, 63%)')
    return ev

# ── 저가매수 참고가 ──────────────────────────────────────────────────
def _buy_zones(df, price):
    """
    급락 종목의 분할매수 참고가 (지정가 주문용).
    ATR(14) = 하루 평균 변동폭. 1차는 현재가에서 반 ATR 아래, 2차는 1 ATR 아래 또는 20일 저점 중 높은 쪽.
    손절 기준은 60일 저점 또는 2 ATR 아래. 신호가 대비 +3% 넘게 오르면 추격 금지.
    """
    hist = df.iloc[:-1]
    tr = (hist['High'] - hist['Low']).combine(
        (hist['High'] - hist['Close'].shift()).abs(), max).combine(
        (hist['Low'] - hist['Close'].shift()).abs(), max)
    atr = float(tr.tail(14).mean())
    low20, low60 = float(hist['Low'].tail(20).min()), float(hist['Low'].tail(60).min())
    z1 = price - 0.5 * atr
    z2 = max(price - atr, low20) if low20 < z1 else price - atr
    stop = min(low60, price - 2 * atr) if low60 < z2 else price - 2 * atr
    return {'z1': round(z1, 2), 'z2': round(z2, 2), 'stop': round(stop, 2),
            'chase': round(price * 1.03, 2), 'atr': round(atr, 2),
            'low20': round(low20, 2), 'low60': round(low60, 2)}


# ── 신호 분류 ────────────────────────────────────────────────────────
def _signal_type(price_chg):
    if price_chg >= 10:  return '급등', '🚀'
    elif price_chg >= 5: return '상승 급증', '📈'
    elif price_chg <= -10: return '급락 경보', '🔴'
    else:                return '하락 급증', '📉'

# ── LLM 원인 추정 ────────────────────────────────────────────────────
_SIGNAL_PROMPT = """\
{ticker} 주식이 오늘 {chg:+.1f}% 급{direction}하면서 거래량이 평소의 {vol:.1f}배 터졌다.
투자자 관점에서 가능한 원인을 한국어 1~2문장으로 추정해줘.
"~가능성" "~추정" 어조 유지. 한자 금지. 40자 이내."""

def _explain(ticker, price_chg, vol_ratio):
    direction = '등' if price_chg > 0 else '락'
    try:
        return groq_client.call(_SIGNAL_PROMPT.format(
            ticker=ticker, chg=price_chg, vol=vol_ratio, direction=direction),
            max_tokens=150)
    except Exception:
        return '원인 분석 불가'

# ── 메시지 포맷 ─────────────────────────────────────────────────────
def format_alert(signals):
    now_str = datetime.now().strftime('%m/%d %H:%M')
    lines   = [f'<b>📡 이상거래량 신호  {now_str}</b>\n']

    for s in signals:
        _, icon = _signal_type(s['price_chg'])
        sign = '+' if s['price_chg'] >= 0 else ''
        info = s.get('signal_info', {})
        is_drop = s['price_chg'] < 0

        if is_drop:
            lines.append(f'<b>📉 A급 급락 — 매수검토</b>')
            lines.append(
                f'{icon} <b>{s["ticker"]}</b>  '
                f'<b>{sign}{s["price_chg"]:.1f}%</b>  |  거래량 {s["vol_ratio"]:.1f}x'
            )
            ev = list(s.get('evidence') or [])
            if info.get('이유'):
                ev.append(f'📰 뉴스: {info["이유"]}'
                          + (f' ({info["급락성격"]}, AI판단 {info["매수판단"]})' if info.get('매수판단') else '')
                          + (f' — {info["뉴스출처"]}' if info.get('뉴스출처') else ''))
            if ev:
                lines.append('근거:')
                lines += [f'  {e}' for e in ev]
            else:
                lines.append('근거: 추가 근거 없음 — 급락 신호만')
        else:
            lines.append(f'<b>🚀 급등 — 선행신호</b>')
            lines.append(
                f'{icon} <b>{s["ticker"]}</b>  '
                f'<b>{sign}{s["price_chg"]:.1f}%</b>  |  거래량 {s["vol_ratio"]:.1f}x'
            )
            if info.get('신호내용'):
                lines.append(f'신호: {info["신호내용"]}')
            if info.get('뉴스출처'):
                lines.append(f'출처: {info["뉴스출처"]}')
            if info.get('판단'):
                lines.append(f'판단: {info["판단"]}')

        lines.append(f'가격: 전일종가 ${s.get("prev_close", "?")} → <b>${s["price"]}</b> '
                     f'(ET {s.get("as_of_et", "?")} 기준, 약 15분 지연)')
        z = s.get('zones')
        if z and is_drop:
            # 백테스트(S&P500 2년, 급락 664건): 1차 지정가 5일내 체결 70%, 20일후 +2.4%(즉시매수 +1.6%).
            # 단 미체결 종목이 더 많이 오름(+4.9%) → 절반 즉시 + 절반 1차 지정가. 2차까지 오면 성과 나빠짐(+0.9%).
            lines.append(f'🎯 매수 방법: 절반은 지금, 절반은 1차 <b>${z["z1"]}</b> 지정가 (5일 유효)')
            lines.append(f'⚠️ ${z["z2"]} 아래로 가면 추가매수 말고 재판단 (하락 지속 신호)')
            lines.append(f'🛑 손절 기준: ${z["stop"]} 이탈 시  |  하루 평균 변동폭 ${z["atr"]}')
        lines.append('')

    lines.append('<i>* 급락: A급(시장 동반 하락 + 이미 약세)만 · 하루 최대 2개 · 0건 정상</i>')
    lines.append('<i>  급등: Groq 선행신호 있음만 전송 / 0건 정상</i>')
    lines.append('<i>  주문 전 메리츠 앱에서 실시간 가격 확인 필수</i>')
    return '\n'.join(lines)

# ── 메인 ────────────────────────────────────────────────────────────
def run_scan(force=False):
    if not force and not _is_market_hours():
        print('  장외 시간 — 스캔 생략')
        return

    print(f'[{datetime.now().strftime("%Y-%m-%d %H:%M")}] 고위험 신호 스캔 시작...')
    signals = scan_universe()

    if not signals:
        print('  기준 미달 — 전송 없음')
        return

    # 알림 로그 업데이트 (오늘 이미 알린 종목 기록)
    log = _load_log()
    log['alerted'].extend(s['ticker'] for s in signals)
    log['drops_sent'] += sum(1 for s in signals if s['price_chg'] < 0)
    _save_log(log)

    print(f'  신호 {len(signals)}개 감지 → 텔레그램 전송')
    msg = format_alert(signals)
    send_telegram(msg)
    print('  전송 완료')


if __name__ == '__main__':
    force = '--force' in sys.argv
    run_scan(force=force)
