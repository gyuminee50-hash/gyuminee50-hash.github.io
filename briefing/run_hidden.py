"""
창 없이(pythonw.exe) 스크립트를 실행하는 래퍼.
작업 스케줄러에서: pythonw.exe run_hidden.py <script.py>
출력은 briefing/logs/<script>.log 에 쌓인다 (게임/전체화면 포커스 뺏김 방지).
"""
import os, sys, runpy, datetime, traceback, subprocess

# 스크립트가 git 등 콘솔 프로그램을 부를 때 검은 CMD 창이 뜨지 않게 (모든 subprocess 기본값)
if os.name == 'nt':
    _orig_popen_init = subprocess.Popen.__init__

    def _no_window_init(self, *args, **kwargs):
        kwargs['creationflags'] = kwargs.get('creationflags', 0) | subprocess.CREATE_NO_WINDOW
        _orig_popen_init(self, *args, **kwargs)

    subprocess.Popen.__init__ = _no_window_init

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_DIR = os.path.join(BASE_DIR, 'logs')
os.makedirs(LOG_DIR, exist_ok=True)

script = os.path.join(BASE_DIR, sys.argv[1])
name = os.path.splitext(os.path.basename(script))[0]
log_path = os.path.join(LOG_DIR, f'{name}.log')

# 1MB 넘으면 .old 로 넘겨서 로그가 무한히 커지지 않게
if os.path.exists(log_path) and os.path.getsize(log_path) > 1_000_000:
    os.replace(log_path, log_path + '.old')

log = open(log_path, 'a', encoding='utf-8', buffering=1)
sys.stdout = sys.stderr = log
print(f'\n===== {datetime.datetime.now():%Y-%m-%d %H:%M:%S} {name} 시작 =====')

os.chdir(BASE_DIR)
sys.argv = [script] + sys.argv[2:]
sys.path.insert(0, BASE_DIR)
try:
    runpy.run_path(script, run_name='__main__')
except Exception:
    traceback.print_exc()
    sys.exit(1)
