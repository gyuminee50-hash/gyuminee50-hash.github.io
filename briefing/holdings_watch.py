"""
보유 종목 가격 감시 + 아침 점검

intraday_check()   : 미국 정규장 중 30분마다 (작업 스케줄러). 조건에 걸릴 때만 즉시 알림.
   - 하루 급락/급등 (일반 -5%/+7%, 레버리지 -8%/+10%)
   - 평균단가 대비 손실 -10/-20/-30/-50% 돌파 (단계별 1회, 회복하면 다시 무장)
   - 최근 20일 저점 이탈 (추세 이탈)
   알림이 나가면 뉴스 헤드라인 + AI 한 줄 진단을 붙인다.
morning_checkup()  : 아침 리뷰(trade_review.py)에 붙는 '보유 종목 점검' 텍스트.
"""
import os, re, json, datetime
from zoneinfo import ZoneInfo
import requests, yfinance as yf

import groq_client
from holdings import get_holdings

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATE    = os.path.join(BASE_DIR, 'holdings_watch_state.json')
ET       = ZoneInfo('America/New_York')
PL_LEVELS = [-10, -20, -30, -50]

with open(os.path.join(BASE_DIR, 'config.json'), encoding='utf-8') as _f:
    _cfg = json.load(_f)


def _tg(text, silent=False):
    requests.post(f"https://api.telegram.org/bot{_cfg['telegram_token']}/sendMessage",
                  json={'chat_id': _cfg['telegram_chat_id'], 'text': text[:4000], 'parse_mode': 'HTML',
                        'disable_notification': silent, 'disable_web_page_preview': True}, timeout=15)


def _load_state():
    try:
        with open(STATE, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {'date': '', 'fired': {}, 'pl_armed': {}}


def _save_state(s):
    with open(STATE + '.tmp', 'w', encoding='utf-8') as f:
        json.dump(s, f, ensure_ascii=False, indent=1)
    os.replace(STATE + '.tmp', STATE)


def _market_open(et):
    m = (et.hour * 60 + et.minute) - (9 * 60 + 30)
    return et.weekday() < 5 and 0 <= m < 390


def _snapshot(tickers):
    """{ticker: {price, prev, chg, low20, date}} — 일봉 기준(약 15분 지연)."""
    raw = yf.download(tickers, period='3mo', interval='1d', group_by='ticker',
                      auto_adjust=True, progress=False, threads=True)
    out = {}
    for tk in tickers:
        try:
            df = (raw[tk] if len(tickers) > 1 else raw).dropna()
            if len(df) < 22:
                continue
            price, prev = float(df['Close'].iloc[-1]), float(df['Close'].iloc[-2])
            out[tk] = {'price': price, 'prev': prev, 'chg': (price / prev - 1) * 100,
                       'low20': float(df['Low'].iloc[:-1].tail(20).min()),
                       'high20': float(df['High'].iloc[:-1].tail(20).max()),
                       'date': df.index[-1].date()}
        except Exception as e:
            print(f'  [{tk}] 시세 오류: {e}')
    return out


def _pl(h, price, rate):
    """원화 기준 손익률(%) — 메리츠 앱 수익률과 같은 계산 (주가 변화 + 환율 변화).
    매입환율을 모르면 달러 기준."""
    if not h.get('avg'):
        return 0.0
    if h.get('fx') and rate:
        return (price * rate / (h['avg'] * h['fx']) - 1) * 100
    return (price / h['avg'] - 1) * 100


def _news(tk, n=3):
    import xml.etree.ElementTree as X
    try:
        r = requests.get(f'https://news.google.com/rss/search?q={tk}+stock&hl=en-US&gl=US&ceid=US:en',
                         timeout=8, headers={'User-Agent': 'Mozilla/5.0'})
        return ' / '.join(i.find('title').text.strip() for i in X.fromstring(r.content).findall('.//item')[:n])
    except Exception:
        return ''


def _diagnose(tk, h, s, reasons, rate=0):
    pl = _pl(h, s['price'], rate)
    prompt = (f"보유종목 {tk}({h['name']}{', 레버리지ETF' if h['leveraged'] else ''}) 알림 사유: {', '.join(reasons)}.\n"
              f"오늘 {s['chg']:+.1f}%, 현재 ${s['price']:.2f}, 평균단가 ${h['avg']:.2f} (원화 손익 {pl:+.1f}%), "
              f"20일 저점 ${s['low20']:.2f}.\n뉴스: {_news(tk) or '없음'}\n"
              "한국어 2줄로만: 1줄째 '원인: ...' (뉴스 근거, 모르면 추정이라고 표시), "
              "2줄째 '권고: 유지|모니터링|분할매수 검토|비중축소 검토|손절 검토 중 하나 — 이유'.")
    try:
        return groq_client.call(prompt, max_tokens=200, temperature=0.2)
    except Exception as e:
        return f'AI 진단 실패: {e}'


def intraday_check(force=False):
    et = datetime.datetime.now(ET)
    if not force and not _market_open(et):
        print('  장외 시간 — 감시 생략')
        return
    import quotes
    H = get_holdings()
    snap = _snapshot(list(H))
    rate = quotes.meritz_rate()
    st = _load_state()
    today = et.date().isoformat()
    if st.get('date') != today:
        st['date'], st['fired'] = today, {}

    alerts = []
    for tk, h in H.items():
        s = snap.get(tk)
        if not s or (not force and s['date'] != et.date()):
            continue                                   # 오늘 장 데이터가 아니면 판단 안 함
        drop, rise = (-8, 10) if h['leveraged'] else (-5, 7)
        fired = st['fired'].setdefault(tk, [])
        reasons = []
        if s['chg'] <= drop and 'drop' not in fired:
            reasons.append(f"하루 급락 {s['chg']:+.1f}%"); fired.append('drop')
        if s['chg'] >= rise and 'rise' not in fired:
            reasons.append(f"하루 급등 {s['chg']:+.1f}% (일부 익절 검토 구간)"); fired.append('rise')
        if s['price'] < s['low20'] and 'low20' not in fired:
            reasons.append(f"20일 저점 ${s['low20']:.2f} 이탈 (추세 이탈)"); fired.append('low20')
        if h['avg']:
            pl = _pl(h, s['price'], rate)
            first = tk not in st['pl_armed']           # 처음 보는 종목: 현재 손실은 기준점으로만 기록
            armed = st['pl_armed'].setdefault(tk, [])
            new = []
            for lv in PL_LEVELS:
                if pl <= lv and lv not in armed:
                    armed.append(lv); new.append(lv)
                elif pl > lv + 5 and lv in armed:
                    armed.remove(lv)                   # 충분히 회복하면 다시 감시
            if new and not first:
                reasons.append(f'원화 손익 {pl:.1f}% (손실 {min(new)}% 선 돌파, 환율 포함)')
        if reasons:
            alerts.append((tk, h, s, reasons))
    _save_state(st)

    if not alerts:
        print(f'  [{et:%H:%M} ET] 보유 {len(H)}종목 이상 없음')
        return
    lines = [f'<b>🚨 보유종목 알림</b>  (ET {et:%m/%d %H:%M}, 약 15분 지연)']
    for tk, h, s, reasons in alerts:
        pl = _pl(h, s['price'], rate)
        lines += ['', f"<b>{tk}</b> ${s['price']:.2f} ({s['chg']:+.1f}%)" + (f"  |  보유 {h['qty']:g}주, 손익 {pl:+.1f}%" if h['qty'] else ''),
                  *[f'• {r}' for r in reasons], _diagnose(tk, h, s, reasons, rate)]
    lines.append('\n<i>주문 전 메리츠 앱에서 실시간 가격 확인</i>')
    _tg('\n'.join(lines))
    print(f'  알림 {len(alerts)}건 발송')


def morning_checkup():
    """아침 리뷰용 '보유 종목 점검' 텍스트 (텔레그램 HTML).
    금액·손익은 메리츠 앱 '해외주식 잔고'와 같은 기준:
      평가 = 최근 체결가(시간외 포함) × 수량 × 현재 환율
      손익 = 평가 - 매입금액(매입 당시 환율), 주가 몫 + 환율 몫으로 나눠 표시"""
    import quotes
    H = get_holdings()
    tks = list(H)
    snap, last, rate = _snapshot(tks), quotes.latest_prices(tks), quotes.meritz_rate()
    rows = []
    for tk, h in H.items():
        s = snap.get(tk)
        if not s or not h['qty']:
            continue
        px = last.get(tk) or s['price']
        fx = h['fx'] or rate
        cost = h['avg'] * fx * h['qty']
        val = px * rate * h['qty']
        rows.append(dict(tk=tk, h=h, s=s, px=px, ext=(px / s['price'] - 1) * 100,
                         cost=cost, val=val, pl=(val / cost - 1) * 100 if cost else 0,
                         price_pl=(px - h['avg']) * h['qty'] * rate,
                         fx_pl=(rate - fx) * h['avg'] * h['qty']))
    if not rows:
        return '\n━━━━━━━━━━\n📊 <b>보유 종목 점검</b>\n⚠️ 투자일지에서 보유 수량을 못 읽어 점검 생략 (파일 위치 확인 필요)'
    cost = sum(r['cost'] for r in rows); val = sum(r['val'] for r in rows)
    ppl = sum(r['price_pl'] for r in rows); fpl = sum(r['fx_pl'] for r in rows)
    lev = sum(r['val'] for r in rows if r['h']['leveraged'])
    for r in rows:
        r['w'] = r['val'] / val * 100

    table = '\n'.join(f"{r['tk']}{'(레버리지)' if r['h']['leveraged'] else ''}: 정규장 종가 ${r['s']['price']:.2f} "
                      f"({r['s']['chg']:+.1f}%), 시간외 ${r['px']:.2f} ({r['ext']:+.1f}%), 원화 손익 {r['pl']:+.1f}%, "
                      f"비중 {r['w']:.0f}%, 20일 저점 ${r['s']['low20']:.2f} / 고점 ${r['s']['high20']:.2f}"
                      for r in rows)
    prompt = ("아래는 개인투자자의 미국주식 보유 현황이다. 냉정한 포트폴리오 코치로서 JSON 한 개만 출력.\n"
              f"{table}\n평가 {val:,.0f}원, 원화 손익 {(val/cost-1)*100:+.1f}% (주가 {ppl:+,.0f}원, 환율 {fpl:+,.0f}원), "
              f"레버리지ETF 비중 {lev/val*100:.0f}%\n"
              '{"종목":{"티커":"한 줄 진단 (추세·손익·다음 체크포인트)", ...},"총평":"포트폴리오 전체 2문장 (집중·레버리지 위험 포함)"}\n'
              '과장 금지(파산·즉각 청산 같은 극단 표현 X), 매매 지시보다 확인할 가격·조건 위주로. '
              '시간외 가격이 종가와 2% 이상 다르면 그 이유(실적 발표 등)를 언급.')
    diag = {}
    try:
        raw = groq_client.call(prompt, max_tokens=900, temperature=0.3)
        diag = json.loads(re.search(r'\{.*\}', raw, re.S).group(0))
    except Exception as e:
        print(f'  [점검] AI 실패: {e}')
    per = diag.get('종목', {}) if isinstance(diag, dict) else {}

    lines = ['', '━━━━━━━━━━', '📊 <b>보유 종목 점검</b>  <i>(메리츠 앱과 같은 기준)</i>',
             f"평가 {val:,.0f}원  |  손익 <b>{val-cost:+,.0f}원 ({(val/cost-1)*100:+.1f}%)</b>",
             f"  └ 주가 {ppl:+,.0f}원 · 환율 {fpl:+,.0f}원 (지금 {rate:,.0f}원)",
             f"레버리지 비중 {lev/val*100:.0f}%"]
    for r in sorted(rows, key=lambda r: -r['val']):
        icon = '🔴' if r['pl'] <= -20 else '🟠' if r['pl'] < 0 else '🟢'
        ext = f" → 시간외 ${r['px']:.2f} ({r['ext']:+.1f}%)" if abs(r['ext']) >= 1.5 else ''
        lines.append(f"{icon} <b>{r['tk']}</b> ${r['s']['price']:.2f} ({r['s']['chg']:+.1f}%){ext} · "
                     f"손익 {r['pl']:+.1f}% · 비중 {r['w']:.0f}%")
        if per.get(r['tk']):
            lines.append(f"   ↳ {per[r['tk']]}")
    if diag.get('총평'):
        lines.append(f"\n🧭 {diag['총평']}")
    lines.append('<i>손익 = 원화 기준(환율 포함). 가격은 시간외 거래까지 반영, 약 15분 지연</i>')
    return '\n'.join(lines)


if __name__ == '__main__':
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    if '--morning' in sys.argv:
        print(morning_checkup())
    else:
        intraday_check(force='--force' in sys.argv)
