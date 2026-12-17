"""
OneDrive 엑셀 파일 위치 찾기.
파일이 OneDrive\\문서 ↔ OneDrive 바로 아래로 옮겨져도 자동으로 따라간다.
"""
import os

ONEDRIVE = os.environ.get('OneDrive') or os.path.join(os.path.expanduser('~'), 'OneDrive')
_DIRS = [ONEDRIVE, os.path.join(ONEDRIVE, '문서'), os.path.join(ONEDRIVE, 'Documents'),
         os.path.join(os.path.expanduser('~'), 'Documents')]


def find(name):
    """name 파일이 있는 첫 경로. 어디에도 없으면 OneDrive 바로 아래 경로."""
    for d in _DIRS:
        p = os.path.join(d, name)
        if os.path.exists(p):
            return p
    return os.path.join(ONEDRIVE, name)


def journal():
    return find('GMCapital_투자일지.xlsx')


def household():
    return find('규민 가계부.xlsx')
