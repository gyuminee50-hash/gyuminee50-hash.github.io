"""
메리츠 체결 알림 문장 → 거래 1건(dict)

방식: 문장 전체를 맞추지 않고 잘 안 바뀌는 핵심 토큰만 잡는다.
  날짜/시각  12/16 18:23
  수량       1주
  통화+가격  USD 81.4000
  매수/매도  '매수' / '매도'
  체결 여부  '체결'
종목명 = 시각과 수량 사이의 텍스트.
토큰을 못 잡으면 Groq로 JSON 추출(fallback). 둘 다 실패하면 None.
"""
import re, json, datetime

_DT    = re.compile(r'(\d{1,2})/(\d{1,2})\s+(\d{1,2}):(\d{2})')
_QTY   = re.compile(r'([\d,]+(?:\.\d+)?)\s*주')
_PRICE = re.compile(r'\b(USD|KRW|HKD|JPY|CNY)\s*([\d,]+(?:\.\d+)?)')


def _side(text):
    has_buy, has_sell = '매수' in text, '매도' in text
    if has_buy == has_sell:          # 둘 다 있거나 둘 다 없으면 판단 불가
        return None
    return '매수' if has_buy else '매도'


def _year_for(month, day, today=None):
    today = today or datetime.date.today()
    year = today.year
    # 1월 초에 12월 말 체결 알림을 처리하는 경우
    if datetime.date(year, month, day) > today + datetime.timedelta(days=1):
        year -= 1
    return year


def parse_rule(text, today=None):
    if '체결' not in text or '취소' in text or '거부' in text:
        return None
    dt, qty, price, side = _DT.search(text), _QTY.search(text), _PRICE.search(text), _side(text)
    if not (dt and qty and price and side):
        return None
    name = text[dt.end():qty.start()]
    name = re.split(r'[|\]>]', name)[-1]                       # 구분자 뒤쪽만
    name = re.sub(r'(주문)?체결\s*(안내|알림)?|해외주식', ' ', name)  # 안내 문구 제거
    name = re.sub(r'\s+', ' ', name).strip(' :-·,')
    if not name:
        return None
    mo, dy, hh, mi = map(int, dt.groups())
    return {
        'date': datetime.date(_year_for(mo, dy, today), mo, dy).isoformat(),
        'time': f'{hh:02d}:{mi:02d}',
        'side': side,
        'name': name,
        'qty': float(qty.group(1).replace(',', '')),
        'currency': price.group(1),
        'price': float(price.group(2).replace(',', '')),
        'source': 'rule',
    }


_LLM_PROMPT = """다음은 증권사 체결 알림이다. 체결이 아니면 null만 출력.
체결이면 JSON 한 줄만 출력: {{"month":int,"day":int,"time":"HH:MM","side":"매수|매도","name":"종목명","qty":number,"currency":"USD 등","price":number}}
알림: {text}"""


def parse_llm(text, today=None):
    import groq_client
    raw = groq_client.call(_LLM_PROMPT.format(text=text), max_tokens=200, temperature=0)
    m = re.search(r'\{.*\}', raw or '', re.S)
    if not m:
        return None
    try:
        j = json.loads(m.group(0))
        mo, dy = int(j['month']), int(j['day'])
        if j['side'] not in ('매수', '매도') or float(j['qty']) <= 0 or float(j['price']) <= 0:
            return None
        return {
            'date': datetime.date(_year_for(mo, dy, today), mo, dy).isoformat(),
            'time': j.get('time', ''), 'side': j['side'], 'name': str(j['name']).strip(),
            'qty': float(j['qty']), 'currency': j.get('currency', 'USD'),
            'price': float(j['price']), 'source': 'llm',
        }
    except Exception:
        return None


def parse(text, today=None, use_llm=True):
    return parse_rule(text, today) or (parse_llm(text, today) if use_llm else None)


if __name__ == '__main__':
    samples = [
        '[메리츠]김*민님 12/16 18:23 SS SPDR PORTFOLIO S&P 500 1주 USD 81.4000에 전량매수체결',
        '[메리츠]김*민님 12/16 18:22 마이크론 테크놀로지 1주 USD 768.0400에 전량매도체결',
        # 문구가 바뀐 경우 가정
        '[메리츠] 12/17 23:41 체결안내 | 엔비디아 3주 일부매수 체결 (USD 1,234.5)',
        '[메리츠]김*민님 주문이 취소되었습니다',
    ]
    for s in samples:
        print(parse(s, today=datetime.date(2026, 12, 17), use_llm=False))
