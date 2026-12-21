"""
체결 알림 우편함 처리기 (메리츠 해외주식)

폰(MacroDroid)이 메리츠 SMART 체결 알림을 비공개 GitHub 저장소 trade-inbox 에 이슈로 넣으면,
투자일지 프로세스(investment_journal.py)가 5분마다 poll() 을 호출해서:
  1) 알림 문장 해석 (trade_parser)
  2) 종목명 → 티커 (name_map.json, 모르면 AI 추정 + 실제 시세로 검증)
  3) 메리츠_거래 시트에 한 줄 기록
  4) 그 거래를 AI가 분석 → 분석히스토리 + trade_reviews.json
  5) 이슈 닫기, 텔레그램에 조용히 '기록 완료'
아침 리뷰 발송은 morning_review() (trade_review.py 가 07:00 에 호출).
"""
import os, re, json, time, datetime, subprocess
import requests
import yfinance as yf

import trade_parser
import groq_client

BASE_DIR     = os.path.dirname(os.path.abspath(__file__))
INBOX_REPO   = 'gyuminee50-hash/trade-inbox'
NAME_MAP     = os.path.join(BASE_DIR, 'name_map.json')
REVIEWS      = os.path.join(BASE_DIR, 'trade_reviews.json')
TRADE_SHEET  = '메리츠_거래'
LEVERAGED    = {'SOXL', 'QLD', 'GGLL', 'TQQQ', 'UPRO', 'SSO', 'NVDL', 'TSLL', 'USD',
                'FNGU', 'TECL', 'SOXS', 'SQQQ', 'SPXL', 'LABU', 'CONL', 'MSTU'}

with open(os.path.join(BASE_DIR, 'config.json'), encoding='utf-8') as _f:
    _cfg = json.load(_f)


# ── 공통 ──────────────────────────────────────────────────────────
def _tg(text, silent=False):
    try:
        requests.post(f"https://api.telegram.org/bot{_cfg['telegram_token']}/sendMessage",
                      json={'chat_id': _cfg['telegram_chat_id'], 'text': text[:4000],
                            'parse_mode': 'HTML', 'disable_notification': silent},
                      timeout=15)
    except Exception as e:
        print(f'  [텔레그램 실패] {e}')


def _load(path, default):
    try:
        with open(path, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return default


def _save(path, data):
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


# ── GitHub 우편함 ─────────────────────────────────────────────────
def _gh_token():
    out = subprocess.run(['git', 'credential', 'fill'], input='protocol=https\nhost=github.com\n\n',
                         capture_output=True, text=True,
                         env={**os.environ, 'GCM_INTERACTIVE': 'never'}).stdout
    return dict(l.split('=', 1) for l in out.splitlines() if '=' in l).get('password')


def _gh(method, path, **kw):
    h = {'Authorization': f'token {_gh_token()}', 'Accept': 'application/vnd.github+json'}
    r = requests.request(method, f'https://api.github.com{path}', headers=h, timeout=20, **kw)
    r.raise_for_status()
    return r.json() if r.content else None


def _open_issues():
    items = _gh('GET', f'/repos/{INBOX_REPO}/issues',
                params={'state': 'open', 'per_page': 50, 'sort': 'created', 'direction': 'asc'})
    return [i for i in items if 'pull_request' not in i]


def _close(num, comment):
    _gh('POST', f'/repos/{INBOX_REPO}/issues/{num}/comments', json={'body': comment})
    _gh('PATCH', f'/repos/{INBOX_REPO}/issues/{num}', json={'state': 'closed'})


# ── 종목명 → 티커 ─────────────────────────────────────────────────
def _norm(s):
    return re.sub(r'[^0-9A-Z가-힣]', '', str(s).upper())


def _price_ok(ticker, price, date):
    """체결가가 그 무렵 실제 거래 범위 안인지 (KST/미국 날짜 차이 감안해 앞뒤 며칠)."""
    try:
        d = datetime.date.fromisoformat(date)
        h = yf.download(ticker, start=d - datetime.timedelta(days=5), end=d + datetime.timedelta(days=2),
                        progress=False, auto_adjust=False)
        if h.empty:
            return False
        lo, hi = float(h['Low'].to_numpy().min()), float(h['High'].to_numpy().max())
        return lo * 0.97 <= price <= hi * 1.03
    except Exception as e:
        print(f'  [검증 오류] {ticker}: {e}')
        return None          # 시세 조회 불가 = 판단 보류


def resolve_ticker(name, price, date):
    nm, key = _load(NAME_MAP, {}), _norm(name)
    # 가장 긴(구체적인) 이름부터 맞춰본다
    for k, t in sorted(nm.items(), key=lambda kv: -len(_norm(kv[0]))):
        nk = _norm(k)
        if key == nk or key.startswith(nk):
            if _price_ok(t, price, date) is not False:   # 시세가 안 맞으면 다른 종목일 수 있음
                return t
            print(f'  [티커 불일치] {name} → {t} 가격 범위 밖, AI 확인')
            break
    raw = groq_client.call(
        f'미국 상장 종목/ETF "{name}" 의 티커만 대문자로 출력. 체결가 약 {price}달러. 모르면 UNKNOWN.',
        max_tokens=20, temperature=0) or ''
    m = re.search(r'\b[A-Z]{1,5}\b', raw)
    if m and m.group(0) != 'UNKNOWN' and _price_ok(m.group(0), price, date):
        nm[name] = m.group(0)
        _save(NAME_MAP, nm)
        print(f'  [티커 학습] {name} → {m.group(0)}')
        return m.group(0)
    return None


# ── 엑셀 기록 ─────────────────────────────────────────────────────
def _first_empty_row(ws):
    r = 3
    while ws.cell(r, 1).value not in (None, ''):
        r += 1
    return r


def _already(ws, t, ticker):
    for r in range(3, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, 9)]
        if (str(v[0]) == t['date'] and v[1] == t['side'] and v[2] == ticker
                and abs(float(v[4] or 0) - t['price']) < 1e-6 and float(v[5] or 0) == t['qty']
                and t['time'] in str(v[7] or '')):
            return True
    return False


def append_trade(ij, wb, t, ticker, rate):
    ws = wb[TRADE_SHEET]
    if _already(ws, t, ticker):
        return False
    r = _first_empty_row(ws)
    vals = [t['date'], t['side'], ticker, t['name'], t['price'], t['qty'], rate, f"자동기록 {t['time']}"]
    fmts = [None, None, None, None, ij.FMT_DEC4, ij.FMT_INT, ij.FMT_INT, None]
    bg = ij.LIGHT if r % 2 == 1 else ij.W
    for ci, (v, f) in enumerate(zip(vals, fmts), 1):
        ij._c(ws, r, ci, v, bg, fmt=f)
    return True


# ── 거래 분석 ─────────────────────────────────────────────────────
def _holdings(ij, wb):
    out = {}
    for tk in ij._parse_tickers(wb, TRADE_SHEET):
        avg, qty = ij._calc_avg(wb, TRADE_SHEET, tk)
        if qty > 0:
            out[tk] = (avg, qty)
    return out


def _price_context(ticker):
    try:
        h = yf.download(ticker, period='1mo', progress=False, auto_adjust=True)['Close'].dropna()
        s = h.iloc[:, 0] if hasattr(h, 'columns') else h
        last, hi, lo = float(s.iloc[-1]), float(s.max()), float(s.min())
        chg5 = (last / float(s.iloc[-6]) - 1) * 100 if len(s) > 6 else 0
        return f'1개월 고가 {hi:.2f} / 저가 {lo:.2f} / 최근 {last:.2f} / 5일 변동 {chg5:+.1f}%'
    except Exception:
        return '시세 맥락 없음'


def _recent_trades(wb, ticker, days=30):
    ws, cut, rows = wb[TRADE_SHEET], datetime.date.today() - datetime.timedelta(days=days), []
    for r in range(3, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, 7)]
        try:
            if v[2] == ticker and datetime.date.fromisoformat(str(v[0])) >= cut:
                rows.append(f'{v[0]} {v[1]} {v[5]}주 @{v[4]}')
        except Exception:
            pass
    return rows[-8:] or ['없음']


_PROMPT = """너는 개인 투자자의 매매를 냉정하게 리뷰하는 코치다. 한국어로, 아래 JSON 한 개만 출력.
투자자가 산/판 이유는 모른다. 시장 상황과 기록으로 합리적인 매매였는지 추론하라.

[거래] {side} {ticker}({name}) {qty}주 @ ${price} ({date} {time} KST)
[이 종목 보유] 평균단가 ${avg} / {hold}주 (거래 반영 후)
[시세 맥락] {ctx}
[최근 30일 이 종목 매매] {recent}
[포트폴리오] 총평가 약 ${total:,.0f} / 이 종목 비중 {weight:.1f}% / 레버리지ETF 비중 {lev:.1f}%
[뉴스] {news}

{{"판정":"{verdicts}","한줄":"...","타이밍":"...","비중":"...","맥락":"...","패턴":"...","제안":"..."}}
판정은 반드시 셋 중 하나. 각 항목 1~2문장, 숫자 근거 포함."""


def analyze(ij, wb, t, ticker, prices):
    hold = _holdings(ij, wb)
    avg, qty = hold.get(ticker, (0, 0))
    vals = {tk: q * (prices.get(tk) or a) for tk, (a, q) in hold.items()}
    total = sum(vals.values()) or 1
    verdicts = '잘 샀다|애매하다|왜 샀는지 모르겠다' if t['side'] == '매수' else '잘 팔았다|애매하다|왜 팔았는지 모르겠다'
    prompt = _PROMPT.format(
        side=t['side'], ticker=ticker, name=t['name'], qty=t['qty'], price=t['price'],
        date=t['date'], time=t['time'], avg=avg, hold=qty, ctx=_price_context(ticker),
        recent=' / '.join(_recent_trades(wb, ticker)), total=total,
        weight=vals.get(ticker, 0) / total * 100,
        lev=sum(v for k, v in vals.items() if k in LEVERAGED) / total * 100,
        news=ij._fetch_news(ticker), verdicts=verdicts)
    raw = groq_client.call(prompt, max_tokens=900, temperature=0.3) or ''
    m = re.search(r'\{.*\}', raw, re.S)
    try:
        return json.loads(m.group(0))
    except Exception:
        return {'판정': '애매하다', '한줄': (raw or 'AI 분석 실패')[:300]}


def _write_history(ij, wb, ticker, a):
    ws, r = wb['분석히스토리'], 2
    while ws.cell(r, 1).value:
        r += 1
    text = f"[{a.get('판정','')}] {a.get('한줄','')} | 제안: {a.get('제안','')}"
    data = [datetime.datetime.now().strftime('%Y-%m-%d %H:%M'), TRADE_SHEET, ticker, '매매분석', text]
    for ci, v in enumerate(data, 1):
        ij._c(ws, r, ci, v, ij.LIGHT if r % 2 == 0 else ij.W, size=9, h='left' if ci == 5 else 'center')


# ── 메인: 우편함 처리 ─────────────────────────────────────────────
def poll(ij):
    """investment_journal 의 네임스페이스(ij)를 받아 _lock 안에서 처리. 기록이 있으면 True."""
    import openpyxl
    try:
        issues = [i for i in _open_issues() if (i.get('title') or '').strip() != '결제']  # 결제는 ledger.py 담당
    except Exception as e:
        print(f'  [우편함] 조회 실패: {e}')
        return False
    if not issues:
        return False

    import principal, quotes
    recorded, done, cash = [], [], []
    with ij._lock:
        try:
            wb = openpyxl.load_workbook(ij.EXCEL_PATH)
        except Exception as e:
            print(f'  [우편함] 엑셀 열기 실패, 다음에 재시도: {e}')
            return False
        rate = ij._usd_krw()
        principal.setup(wb)
        for it in issues:
            text = (it.get('body') or it.get('title') or '').strip()
            c = principal.parse_cash(text)
            if c:                                       # 메리츠 입금/출금 → 투자원금
                principal.add(wb, c[0], c[1], '메리츠 알림 자동기록')
                cash.append(c)
                done.append((it['number'], f'투자원금 {c[0]} {c[1]:,}원'))
                continue
            t = trade_parser.parse(text)
            if not t:
                done.append((it['number'], '체결 알림이 아니거나 해석 실패 — 무시'))
                if '체결' in text:
                    _tg(f'⚠️ 체결 알림을 못 읽었어요. 직접 확인해주세요:\n{text}')
                continue
            ticker = resolve_ticker(t['name'], t['price'], t['date'])
            if not ticker:
                done.append((it['number'], f"티커 확인 실패: {t['name']}"))
                _tg(f"⚠️ 종목을 확정하지 못해 기록하지 않았어요: {t['name']} "
                    f"{t['side']} {t['qty']:g}주 @ ${t['price']}\n엑셀에 직접 적거나 Claude에게 알려주세요.")
                continue
            if append_trade(ij, wb, t, ticker, quotes.base_rate(t['date'], rate)):   # 메리츠 매입환율 = 매매기준율
                recorded.append((t, ticker))
            done.append((it['number'], f"기록: {ticker} {t['side']} {t['qty']:g}주 @ {t['price']}"))

        reviews = _load(REVIEWS, [])
        if recorded or cash:
            prices = ij._us_prices(list(_holdings(ij, wb)))
            for t, ticker in recorded:
                a = analyze(ij, wb, t, ticker, prices)
                _write_history(ij, wb, ticker, a)
                reviews.append({**t, 'ticker': ticker, 'analysis': a, 'sent': False})
            for attempt in range(8):
                try:
                    wb.save(ij.EXCEL_PATH)
                    break
                except PermissionError:
                    print(f'  [우편함] 엑셀 열려있음 — {attempt+1}회 재시도')
                    time.sleep(5)
            else:
                print('  [우편함] 저장 실패 — 이슈 유지, 다음에 재시도')
                return False
            _save(REVIEWS, reviews)

    for num, msg in done:
        try:
            _close(num, msg)
        except Exception as e:
            print(f'  [우편함] 이슈 #{num} 닫기 실패: {e}')
    for kind, amt in cash:
        _tg(f'💰 투자원금 {kind} 기록: {amt:,}원 (틀리면 투자원금 시트에서 고치면 돼요)', silent=True)
    for t, ticker in recorded:
        print(f"  [우편함] 기록 {ticker} {t['side']} {t['qty']:g}주 @ ${t['price']}")
        _tg(f"📝 기록 완료: {ticker} {t['side']} {t['qty']:g}주 @ ${t['price']} ({t['time']})", silent=True)
    return bool(recorded or cash)


# ── 아침 리뷰 ─────────────────────────────────────────────────────
_ICON = {'잘 샀다': '👍', '잘 팔았다': '👍', '애매하다': '🤔',
         '왜 샀는지 모르겠다': '❓', '왜 팔았는지 모르겠다': '❓'}


def morning_review():
    reviews = _load(REVIEWS, [])
    todo = [r for r in reviews if not r.get('sent')]
    lines = [f'🌅 <b>아침 리뷰</b> ({datetime.date.today():%m/%d})', '━━━━━━━━━━']
    if not todo:
        lines.append('밤사이 체결된 매매 없음')
    for i, r in enumerate(todo, 1):
        a = r['analysis']
        side = '🟢' if r['side'] == '매수' else '🔴'
        lines += [f"\n<b>{i}) {side} {r['ticker']} {r['qty']:g}주 {r['side']} @ ${r['price']}</b> ({r['date'][5:]} {r['time']})",
                  f"판정: {_ICON.get(a.get('판정'), '🤔')} <b>{a.get('판정', '')}</b> — {a.get('한줄', '')}"]
        for k in ('타이밍', '비중', '맥락', '패턴'):
            if a.get(k):
                lines.append(f'• {k}: {a[k]}')
        if a.get('제안'):
            lines.append(f"→ 제안: {a['제안']}")
    try:
        import holdings_watch
        lines.append(holdings_watch.morning_checkup())
    except Exception as e:
        lines.append(f'\n(보유 종목 점검 실패: {e})')
    _tg('\n'.join(lines))
    for r in todo:
        r['sent'] = True
    _save(REVIEWS, reviews[-300:])
    print(f'[아침 리뷰] {len(todo)}건 발송')
