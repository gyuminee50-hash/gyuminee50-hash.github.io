"""
개선 제안 버튼·답장 받기 — investment_journal 의 우편함 루프가 5분마다 poll() 호출.
  버튼(👍/🤔/👎)  → ideas.json 해당 제안 status 기록
  제안 메시지에 답장 → 그 메시지의 제안들에 코멘트 저장 ("2번 ..." 으로 시작하면 2번에만)
"""
import re, json, os
import requests

import idea_report as R

_API = f"https://api.telegram.org/bot{R._cfg['telegram_token']}"
_CHAT = str(R._cfg['telegram_chat_id'])
_LABEL = {'채택': '👍 해줘 — Claude 작업 목록에 올렸어요', '나중': '🤔 나중에 — 보류로 기록',
          '별로': '👎 별로 — 비슷한 제안은 앞으로 안 보낼게요'}


def poll():
    d = R.load()
    try:
        ups = requests.get(f'{_API}/getUpdates', params={
            'offset': d.get('offset', 0), 'timeout': 0,
            'allowed_updates': json.dumps(['callback_query', 'message'])}, timeout=15).json().get('result', [])
    except Exception as e:
        print(f'  [제안 반응] 읽기 실패: {e}')
        return 0
    n = 0
    for u in ups:
        d['offset'] = u['update_id'] + 1
        cq = u.get('callback_query')
        if cq and str(cq['message']['chat']['id']) == _CHAT and cq.get('data', '').startswith('idea:'):
            _, iid, st = cq['data'].split(':')
            idea = next((i for i in d['ideas'] if str(i['id']) == iid), None)
            msg = '이미 지난 제안이에요'
            if idea:
                idea['status'] = st
                msg = f"{idea.get('no', '')}번 {_LABEL[st]}"
                n += 1
            requests.post(f'{_API}/answerCallbackQuery',
                          json={'callback_query_id': cq['id'], 'text': msg}, timeout=10)
            continue
        m = u.get('message')
        if m and str(m['chat']['id']) == _CHAT and m.get('reply_to_message') and m.get('text'):
            rid = m['reply_to_message']['message_id']
            targets = [i for i in d['ideas'] if i.get('msg_id') == rid]
            num = re.match(r'\s*(\d)\s*번?', m['text'])
            if num:
                targets = [i for i in targets if i.get('no') == int(num.group(1))] or targets
            for i in targets:
                i['comment'] = (i.get('comment', '') + ' / ' if i.get('comment') else '') + m['text'][:300]
            if targets:
                n += 1
                requests.post(f'{_API}/sendMessage', json={
                    'chat_id': _CHAT, 'text': '💬 코멘트 저장했어요. 다음 제안부터 반영돼요.',
                    'reply_to_message_id': m['message_id'], 'disable_notification': True}, timeout=10)
    if ups:
        R.save(d)
    if n:
        print(f'  [제안 반응] {n}건 기록')
    return n


def backlog():
    """👍 받은 제안 목록 (Claude 작업용)."""
    return [i for i in R.load()['ideas'] if i.get('status') == '채택']


if __name__ == '__main__':
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    poll()
    for i in backlog():
        print(f"[{i['date']}] {i['제목']} — {i.get('제안', '')} {('/ 코멘트: ' + i['comment']) if i.get('comment') else ''}")
