"""아침 매매 리뷰 발송 — 작업 스케줄러가 매일 아침 실행 (밤사이 체결된 거래의 AI 분석을 텔레그램으로)."""
import sys
sys.stdout.reconfigure(encoding='utf-8')
import trade_inbox

if __name__ == '__main__':
    trade_inbox.morning_review()
