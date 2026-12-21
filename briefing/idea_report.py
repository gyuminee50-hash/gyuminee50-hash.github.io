"""
매일 저녁 개선 제안 3개 (텔레그램) — 예전 'AP 분석관 업그레이드 제안'을 다시 설계.

예전 방식의 문제
  - AI가 데이터 없이 상상으로 기능을 지어냄 (이미 있는 기능·없는 기능 구분 못 함)
  - 좋다/별로다를 전할 방법이 없어 매일 비슷한 제안이 반복

지금 방식
  1) 근거 수집: 최근 24시간 로그 오류, 신호 성적, 보유 손익, 최근 매매, 현재 켜진 자동화 목록
  2) AI가 후보 5개 → 근거 없는 것·과거와 겹치는 것·'별로' 받은 것과 비슷한 것 제거 → 3개
  3) 메시지마다 버튼: 👍 해줘 / 🤔 나중에 / 👎 별로  (메시지에 답장하면 코멘트로 저장)
  4) 반응은 ideas.json 에 쌓이고, 다음 제안 때 AI에게 '좋아한 것/싫어한 것'으로 같이 넘김
  5) 👍 받은 제안은 Claude 작업 목록 — PC에서 Claude에게 "채택된 아이디어 해줘" 하면 구현
"""
import os, re, json, glob, sqlite3, datetime, subprocess
import requests

import groq_client

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
IDEAS = os.path.join(BASE_DIR, 'ideas.json')
OLD_HISTORY = os.path.join(BASE_DIR, 'proposal_history.json')
AREAS = ['투자 판단', '신호 품질', '리스크 관리', '자동화 안정성', '편의·가계부']

with open(os.path.join(BASE_DIR, 'config.json'), encoding='utf-8') as _f:
    _cfg = json.load(_f)


# ── 저장소 ─────────────────────────────────────────────────────────
def load():
    try:
        with open(IDEAS, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        d = {'ideas': [], 'offset': 0}
        try:                                         # 예전 제안 제목도 중복 방지용으로 가져옴
            with open(OLD_HISTORY, encoding='utf-8') as f:
                for t, day in json.load(f).items():
                    d['ideas'].append({'id': len(d['ideas']) + 1, 'date': day, '제목': t,
                                       'status': '보냄(옛 방식)'})
        except Exception:
            pass
        return d


def save(d):
    with open(IDEAS + '.tmp', 'w', encoding='utf-8') as f:
        json.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(IDEAS + '.tmp', IDEAS)


# ── 근거 수집 ───────────────────────────────────────────────────────
def _features():
    """지금 켜져 있는 자동화 목록 (작업 스케줄러 + 각 스크립트 첫 줄 설명)."""
    try:
        out = subprocess.run(
            ['powershell', '-NoProfile', '-Command',
             "Get-ScheduledTask -TaskName 'GMCapital_*' | ForEach-Object { $_.TaskName + '|' + $_.State + '|' + $_.Actions[0].Arguments }"],
            capture_output=True, text=True, timeout=30, encoding='utf-8', errors='ignore').stdout
    except Exception:
        out = ''
    lines, seen = [], set()
    for ln in out.splitlines():
        parts = ln.split('|')
        if len(parts) < 3 or parts[0] in seen:
            continue
        seen.add(parts[0])
        m = re.search(r'(\w+\.py)', parts[2])
        desc = ''
        if m and os.path.exists(os.path.join(BASE_DIR, m.group(1))):
            src = open(os.path.join(BASE_DIR, m.group(1)), encoding='utf-8', errors='ignore').read(1500)
            d = re.search(r'"""\s*\n?(.+?)\n', src)
            desc = d.group(1).strip() if d else ''
        state = '꺼짐' if parts[1] == 'Disabled' else '켜짐'
        lines.append(f"- {parts[0].replace('GMCapital_', '')} ({state}): {desc}")
    lines.append('- 투자일지 자동기록: 메리츠 체결·입금 알림 → 5분 안에 엑셀 자동 기록 + 텔레그램 기록 완료 알림, 매매마다 AI 복기(아침 7시)')
    lines.append('- 아침 보유종목 점검: 원화 손익(메리츠 앱 기준), 레버리지 비중, 종목별 AI 진단')
    lines.append('- 장중 보유종목 감시: 급락·급등, 20일 저점 이탈, 손실 -10/-20/-30/-50% 단계 알림')
    lines.append('- 모닝브리핑 기사마다: 내 보유종목 영향(↑↓) + 체크포인트')
    lines.append('- 주간 신호 성적표(일요일): A급 급락·급등 신호의 5일·10일 뒤 성과')
    lines.append('- 가계부: 카드 결제 알림 → 규민 가계부 카드내역 (알림 연결은 아직 준비 중)')
    return '\n'.join(lines)


def _log_health(hours=24):
    """최근 24시간 각 스크립트 실행 중 난 오류 요약."""
    since = datetime.datetime.now() - datetime.timedelta(hours=hours)
    res = []
    for path in glob.glob(os.path.join(BASE_DIR, 'logs', '*.log')):
        name = os.path.basename(path)[:-4]
        try:
            text = open(path, encoding='utf-8', errors='ignore').read()[-60000:]
        except Exception:
            continue
        errs, cur_ok = [], False
        for ln in text.splitlines():
            m = re.match(r'===== (\d{4}-\d\d-\d\d \d\d:\d\d:\d\d)', ln)
            if m:
                cur_ok = datetime.datetime.strptime(m.group(1), '%Y-%m-%d %H:%M:%S') >= since
                continue
            if cur_ok and re.search(r'오류|실패|Traceback|Error|error', ln) and '긴급도' not in ln:
                errs.append(re.sub(r'org_\w+|https?://\S+', '', ln.strip())[:140])
        if errs:
            uniq = list(dict.fromkeys(errs))
            res.append(f"- {name}: 오류 {len(errs)}줄. 예) " + ' / '.join(uniq[:2]))
    return '\n'.join(res) or '- 최근 24시간 오류 없음'


def _signals():
    try:
        c = sqlite3.connect(os.path.join(BASE_DIR, 'gmcapital.db'))
        since = (datetime.datetime.now() - datetime.timedelta(days=30)).isoformat()
        rows = c.execute("SELECT signal_type, COUNT(*) FROM signals WHERE flagged_at >= ? "
                         "AND status != 'stale' GROUP BY signal_type", (since,)).fetchall()
        ev = c.execute("SELECT COUNT(*) FROM signals s JOIN outcomes o ON o.signal_id = s.id "
                       "WHERE s.flagged_at >= ?", (since,)).fetchone()[0]
        c.close()
        if not rows:
            return '- 최근 30일 발송 신호 0건 (A급 급락은 시장 동반 하락일에만 나옴)'
        return '- 최근 30일 신호: ' + ', '.join(f'{t} {n}건' for t, n in rows) + f' / 결과 채점 {ev}건'
    except Exception as e:
        return f'- 신호 DB 읽기 실패: {e}'


def _portfolio():
    try:
        import holdings, quotes
        H = holdings.get_holdings()
        px, rate = quotes.latest_prices(list(H)), quotes.meritz_rate()
        parts, cost, val, lev = [], 0, 0, 0
        for tk, h in H.items():
            c = h['avg'] * (h['fx'] or rate) * h['qty']; v = (px.get(tk) or 0) * rate * h['qty']
            cost += c; val += v; lev += v if h['leveraged'] else 0
            parts.append(f"{tk} {(v / c - 1) * 100:+.0f}%")
        return (f"- 보유 {len(H)}종목, 원화 손익 {(val / cost - 1) * 100:+.1f}%, 레버리지 비중 {lev / val * 100:.0f}%\n"
                f"- 종목별: {', '.join(parts)}")
    except Exception as e:
        return f'- 보유 현황 읽기 실패: {e}'


def _trades():
    try:
        with open(os.path.join(BASE_DIR, 'trade_reviews.json'), encoding='utf-8') as f:
            rv = json.load(f)[-5:]
        if not rv:
            return '- 최근 매매 기록 없음 (체결 알림 자동기록 대기 중)'
        return '\n'.join(f"- {r['date']} {r['ticker']} {r['side']} → AI 판정 {r['analysis'].get('판정', '')}" for r in rv)
    except Exception:
        return '- 최근 매매 기록 없음'


def _prefs(d):
    def pick(st):
        return [i for i in d['ideas'] if i.get('status') == st][-8:]
    out = []
    for st, label in (('채택', '👍 CEO가 해달라고 한 제안'), ('별로', '👎 CEO가 별로라고 한 제안'),
                      ('나중', '🤔 나중에 하자고 한 제안')):
        items = pick(st)
        if items:
            out.append(label + ':\n' + '\n'.join(
                f"- {i['제목']}" + (f" (코멘트: {i['comment']})" if i.get('comment') else '') for i in items))
    comments = [i for i in d['ideas'] if i.get('comment') and i.get('status') not in ('채택', '별로', '나중')][-5:]
    if comments:
        out.append('💬 CEO 코멘트:\n' + '\n'.join(f"- {i['제목']}: {i['comment']}" for i in comments))
    return '\n\n'.join(out) or '(아직 반응 없음)'


# ── 생성 ───────────────────────────────────────────────────────────
_SYSTEM = """너는 GM Capital 자동투자비서 시스템(텔레그램 봇 ROY)의 개선 담당이다.
CEO는 계리사 출신 개인투자자, 메리츠 계좌로 미국주식 운용. 시장 패닉 때 좋은 종목을 싸게 사는 걸 원하고,
알림은 적고 확실한 것만 원한다. 매매 권한은 절대 쓰지 않는다(조회만).
한국어 쉬운 말로만. 영어 약어 금지(종목 티커는 허용)."""


def _too_similar(a, b):
    stop = {'분석', '추가', '자동', '자동화', '시스템', '기능', '알림', '개선', '관리', '제공', '강화', '실시간'}
    ka = {w for w in re.findall(r'[가-힣A-Za-z]{2,}', a) if w not in stop}
    kb = {w for w in re.findall(r'[가-힣A-Za-z]{2,}', b) if w not in stop}
    return len(ka & kb) >= 2


def generate(d, count=3):
    past = [i['제목'] for i in d['ideas']][-60:]
    prompt = f"""[지금 켜진 자동화]
{_features()}

[최근 24시간 오류]
{_log_health()}

[신호 성적]
{_signals()}

[포트폴리오]
{_portfolio()}

[최근 매매]
{_trades()}

[CEO 반응 기록 — 좋아한 방향은 더, 싫어한 방향은 피할 것]
{_prefs(d)}

[이미 보낸 제안 제목 — 겹치면 안 됨]
{chr(10).join('- ' + t for t in past[-40:]) or '없음'}

위 데이터를 보고 이 시스템을 더 좋게 만들 개선안 5개를 만들어라.
규칙:
- '근거'에는 위 데이터에서 실제로 보이는 사실을 그대로 인용 (데이터에 없는 문제를 지어내지 말 것)
- 이미 켜진 기능을 다시 제안하지 말 것. 개선이면 무엇이 어떻게 바뀌는지 분명히
- 1회성 분석이 아니라 한 번 만들면 계속 도움되는 것
- 영역은 {', '.join(AREAS)} 중 하나, 5개가 최소 3개 영역에 걸치게
- 오류가 있으면 그 해결을 1개는 반드시 포함
JSON 배열 하나만 출력:
[{{"제목":"15자 이내","영역":"...","근거":"데이터 인용 1문장","제안":"어떻게 작동하는지 1~2문장","효과":"CEO에게 뭐가 좋아지는지 1문장","난이도":"쉬움|보통|어려움"}}, ...]"""
    raw = groq_client.call(prompt, system=_SYSTEM, max_tokens=950, temperature=0.6)
    raw = re.sub(r'<think>.*?</think>', '', raw, flags=re.S)
    cands = json.loads(re.search(r'\[.*\]', raw, re.S).group(0))

    disliked = [i['제목'] for i in d['ideas'] if i.get('status') == '별로']
    picked, areas = [], set()
    for c in cands:
        t = str(c.get('제목', '')).strip()
        if not t or len(str(c.get('근거', ''))) < 8:
            continue
        if any(_too_similar(t, p) for p in past + disliked + [x['제목'] for x in picked]):
            print(f'  [제외: 겹침] {t}')
            continue
        picked.append(c)
    first, rest = [], []                              # 영역이 겹치지 않는 것부터 앞으로
    for c in picked:
        (rest if c.get('영역') in areas else first).append(c)
        areas.add(c.get('영역'))
    return (first + rest)[:count]


# ── 발송 ───────────────────────────────────────────────────────────
def _h(t):
    return str(t).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def send(d, ideas):
    today = datetime.date.today().isoformat()
    base = max([i['id'] for i in d['ideas']] or [0])
    lines = [f'💡 <b>오늘의 개선 제안</b> ({today[5:]})', '<i>버튼으로 골라주세요. 이 메시지에 답장하면 코멘트로 저장돼요.</i>']
    kb = []
    for n, c in enumerate(ideas, 1):
        c.update(id=base + n, date=today, status='보냄', no=n)
        lines += ['', f"<b>{n}. {_h(c['제목'])}</b>  <i>[{_h(c.get('영역', ''))} · {_h(c.get('난이도', ''))}]</i>",
                  f"📌 근거: {_h(c.get('근거', ''))}",
                  f"🔧 제안: {_h(c.get('제안', ''))}",
                  f"✨ 효과: {_h(c.get('효과', ''))}"]
        kb.append([{'text': f'{n} 👍 해줘', 'callback_data': f"idea:{c['id']}:채택"},
                   {'text': f'{n} 🤔 나중에', 'callback_data': f"idea:{c['id']}:나중"},
                   {'text': f'{n} 👎 별로', 'callback_data': f"idea:{c['id']}:별로"}])
    r = requests.post(f"https://api.telegram.org/bot{_cfg['telegram_token']}/sendMessage",
                      json={'chat_id': _cfg['telegram_chat_id'], 'text': '\n'.join(lines), 'parse_mode': 'HTML',
                            'disable_web_page_preview': True, 'reply_markup': {'inline_keyboard': kb}},
                      timeout=15).json()
    if not r.get('ok'):
        raise Exception(r)
    for c in ideas:
        c['msg_id'] = r['result']['message_id']
    d['ideas'].extend(ideas)
    save(d)


def main(preview=False):
    d = load()
    ideas = generate(d)
    if not ideas:
        print('[제안] 쓸 만한 새 제안 없음 — 발송 생략')
        return
    if preview:
        print(json.dumps(ideas, ensure_ascii=False, indent=1))
        return
    send(d, ideas)
    print(f'[제안] {len(ideas)}건 발송')


if __name__ == '__main__':
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    main(preview='--preview' in sys.argv)
