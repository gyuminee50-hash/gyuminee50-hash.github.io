"""
Groq 공통 클라이언트
모든 스크립트가 이 모듈을 통해 Groq API를 호출 — URL/Model 하드코딩 제거
"""
import json, os, re, time, requests

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(BASE_DIR, 'config.json'), 'r', encoding='utf-8') as f:
    _cfg = json.load(f)

URL   = 'https://api.groq.com/openai/v1/chat/completions'
MODEL = _cfg.get('groq_model', 'qwen/qwen3.8-27b')
KEY   = _cfg.get('groq_api_key', '')


def call(prompt, max_tokens=600, temperature=0.3, model=None, system=None):
    """Groq API 단일 호출. model/system 지정 가능."""
    messages = []
    if system:
        messages.append({'role': 'system', 'content': system})
    messages.append({'role': 'user', 'content': prompt})
    for attempt in range(4):
        resp = requests.post(
            URL,
            headers={'Authorization': f'Bearer {KEY}', 'Content-Type': 'application/json'},
            json={'model': model or MODEL,
                  'messages': messages,
                  'temperature': temperature,
                  'max_tokens': max_tokens},
            timeout=30,
        )
        data = resp.json()
        if 'error' not in data:
            return data['choices'][0]['message']['content'].strip()
        msg = data['error'].get('message', str(data['error']))
        # 무료 한도(분당 토큰) 초과 → 안내된 시간만큼 기다렸다 재시도
        if resp.status_code == 429 or 'rate limit' in msg.lower():
            m = re.search(r'try again in ([\d.]+)s', msg)
            time.sleep(min(float(m.group(1)) + 1 if m else 20, 65))
            continue
        raise Exception(msg)
    raise Exception(msg)
