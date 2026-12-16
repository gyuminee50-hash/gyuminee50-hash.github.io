"""
gmcapital.db 일일 백업 (두 곳)
 1) OneDrive/GMCapital_backup/gmcapital_YYYYMMDD.db  — 최근 7개 유지
 2) 비공개 GitHub 저장소 gmcapital-backup — 매일 커밋 (git 기록에 전체 이력 보존)
사용 중인 DB도 안전하게 복사하도록 sqlite backup API 사용.
"""
import os, glob, sqlite3, datetime, subprocess

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE_DIR, 'gmcapital.db')
ONEDRIVE = os.environ.get('OneDrive') or os.path.join(os.path.expanduser('~'), 'OneDrive')
DEST_DIR = os.path.join(ONEDRIVE, 'GMCapital_backup')
GIT_REPO = os.path.join(os.path.expanduser('~'), 'gmcapital-backup')
KEEP = 7
today = datetime.date.today()


def sqlite_copy(dest):
    src = sqlite3.connect(SRC)
    dst = sqlite3.connect(dest)
    with dst:
        src.backup(dst)
    dst.close()
    src.close()


# 1) OneDrive
os.makedirs(DEST_DIR, exist_ok=True)
dest = os.path.join(DEST_DIR, f'gmcapital_{today:%Y%m%d}.db')
sqlite_copy(dest)
print(f'[백업] OneDrive: {dest} ({os.path.getsize(dest) // 1024} KB)')
for old in sorted(glob.glob(os.path.join(DEST_DIR, 'gmcapital_*.db')))[:-KEEP]:
    os.remove(old)
    print(f'[백업] 오래된 백업 삭제: {os.path.basename(old)}')

# 2) 비공개 GitHub
try:
    sqlite_copy(os.path.join(GIT_REPO, 'gmcapital.db'))
    import shutil
    for extra in ('name_map.json', 'trade_reviews.json'):   # 종목 표 + 매매 분석 기록
        if os.path.exists(os.path.join(BASE_DIR, extra)):
            shutil.copy2(os.path.join(BASE_DIR, extra), os.path.join(GIT_REPO, extra))
    git = lambda *a: subprocess.run(['git', '-C', GIT_REPO, *a], capture_output=True, text=True,
                                    encoding='utf-8', env={**os.environ, 'GCM_INTERACTIVE': 'never'})
    git('add', 'gmcapital.db', 'name_map.json')
    git('add', '--ignore-errors', 'trade_reviews.json')
    if git('diff', '--cached', '--quiet').returncode == 0:
        print('[백업] GitHub: 변경 없음 — 생략')
    else:
        git('commit', '-m', f'DB 백업 {today.isoformat()}')
        r = git('push', '-u', 'origin', 'main')
        print('[백업] GitHub: push 완료' if r.returncode == 0 else f'[백업] GitHub push 실패: {r.stderr}')
except Exception as e:
    print(f'[백업] GitHub 백업 실패: {e}')
