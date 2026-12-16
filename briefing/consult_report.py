"""
주간 신호 성적표 — 매주 일요일 아침 (작업 스케줄러)
급락 A급 / 급등 신호가 실제로 어땠는지 T+5·T+10 수익과 S&P 대비 초과수익으로 채점해 보여준다.

예전 '야간 컨설팅'은 매일 밤 채점 0건짜리 빈 성적표('적중률 0%, alpha None%')와
데이터 없이 AI가 지어낸 '도메인 인사이트'를 보내서 폐기. AI 개선안은 채점이 5건 이상 쌓였을 때만 붙인다.
"""
import json, os, sys, requests
from datetime import datetime, timedelta

sys.stdout.reconfigure(encoding='utf-8')

import groq_client
from db_setup import get_conn

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(BASE_DIR, 'config.json'), 'r', encoding='utf-8') as f:
    _api_cfg = json.load(f)

LOOKBACK_DAYS = 90


def _send_telegram(text):
    requests.post(f"https://api.telegram.org/bot{_api_cfg['telegram_token']}/sendMessage",
                  json={'chat_id': _api_cfg['telegram_chat_id'], 'text': text[:4000],
                        'parse_mode': 'HTML', 'disable_notification': True}, timeout=15)


def _rows():
    cutoff = (datetime.now() - timedelta(days=LOOKBACK_DAYS)).isoformat()
    conn = get_conn()
    rows = conn.execute(
        """SELECT s.flagged_at, s.ticker, s.signal_type, s.price_at_flag,
                  o.ret_t5, o.ret_t10, o.alpha_t5, o.mae
           FROM signals s LEFT JOIN outcomes o ON s.id = o.signal_id
           WHERE s.flagged_at >= ? AND s.status != 'stale' AND s.source = 'VolumeScanner'
           ORDER BY s.flagged_at DESC""", (cutoff,)).fetchall()
    conn.close()
    return [dict(zip(('at', 'tk', 'type', 'px', 'r5', 'r10', 'a5', 'mae'), r)) for r in rows]


def _summary(rs, label):
    done = [r for r in rs if r['r5'] is not None]
    if not rs:
        return [f'{label}: 신호 0건']
    out = [f'<b>{label}</b>: 신호 {len(rs)}건 · 채점 {len(done)}건']
    if done:
        avg = lambda k: sum(r[k] for r in done if r[k] is not None) / max(1, sum(r[k] is not None for r in done))
        win = sum(r['r5'] > 0 for r in done) / len(done) * 100
        out.append(f'  5일 후 평균 {avg("r5"):+.1f}% · 승률 {win:.0f}% · S&P 대비 {avg("a5"):+.1f}%p')
        if any(r['r10'] is not None for r in done):
            out.append(f'  10일 후 평균 {avg("r10"):+.1f}%')
    return out


def run_consult():
    print(f'[{datetime.now():%Y-%m-%d %H:%M}] 주간 신호 성적표...')
    rs = _rows()
    drops = [r for r in rs if r['type'] == '급락A급']
    surges = [r for r in rs if r['type'] != '급락A급']

    lines = [f'<b>📊 주간 신호 성적표</b>  (최근 {LOOKBACK_DAYS}일)', '']
    lines += _summary(drops, '📉 급락 A급 (매수 신호)')
    lines += _summary(surges, '🚀 급등 (참고 신호)')

    if drops:
        lines += ['', '<b>급락 A급 신호별</b>']
        for r in drops[:10]:
            res = (f"5일 {r['r5']:+.1f}%" + (f" · 10일 {r['r10']:+.1f}%" if r['r10'] is not None else '')
                   + (f" · 중간 최대 {r['mae']:+.1f}%" if r['mae'] is not None else '')) if r['r5'] is not None else '채점 대기'
            lines.append(f"• {r['at'][5:10]} {r['tk']} ${r['px']} → {res}")

    done = [r for r in drops if r['r5'] is not None]
    if len(done) >= 5:
        try:
            detail = '\n'.join(f"{r['tk']}: 5일 {r['r5']:+.1f}%, 10일 {r['r10']}, S&P대비 {r['a5']}" for r in done)
            tip = groq_client.call(
                '급락 매수 신호(시장 동반 -1%↓ + 이미 약세 종목)의 실제 성적이다.\n' + detail +
                '\n백테스트 기대치는 20일 후 평균 +2~8%, 승률 58~71%. 실제가 기대치와 맞는지, '
                '기준을 바꿀 근거가 있는지 한국어 2문장으로. 표본이 적으면 판단 보류라고 말할 것.',
                max_tokens=250, temperature=0.2)
            lines += ['', f'🧭 {tip}']
        except Exception as e:
            print(f'  [AI 코멘트 실패] {e}')
    elif not rs:
        lines += ['', '<i>신호가 없는 건 정상이에요 — A급 급락은 시장 패닉 때만 나옵니다.</i>']

    _send_telegram('\n'.join(lines))
    print('✅ 주간 성적표 발송')


if __name__ == '__main__':
    run_consult()
