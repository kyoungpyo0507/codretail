"""
append_values.py 실행 전 상태로 되돌리기 (backup 폴더의 파일을 원래 위치로 복사)

사용 예:
  python restore_backup.py            # 가장 최근 백업으로 되돌리기
  python restore_backup.py --list     # 백업 목록 보기
  python restore_backup.py 20261209_124500
"""
import argparse
import glob
import os
import shutil
import sys
import time

import pythoncom
import win32com.client as win32

from append_values import BACKUP_ROOT, REPORT_PATH, find_workbook
from oakley_sales_flow import STORE_MAP, log


def original_paths():
    m = {os.path.basename(REPORT_PATH): REPORT_PATH}
    for folder in STORE_MAP:
        p = find_workbook(folder)
        if p:
            m[os.path.basename(p)] = p
    return m


def close_if_open(paths):
    try:
        xl = win32.GetActiveObject("Excel.Application")
    except pythoncom.com_error:
        return
    # 원드라이브 파일은 FullName 이 https 주소로 나오므로 파일 이름으로 비교
    targets = {os.path.basename(p).lower() for p in paths}
    for w in list(xl.Workbooks):
        if w.Name.lower() in targets:
            w.Close(SaveChanges=False)
    time.sleep(1.5)  # 파일 잠금이 풀릴 때까지


def main():
    p = argparse.ArgumentParser()
    p.add_argument("name", nargs="?", help="백업 폴더 이름 (기본: 가장 최근)")
    p.add_argument("--list", action="store_true")
    a = p.parse_args()
    backups = sorted(d for d in glob.glob(os.path.join(BACKUP_ROOT, "*")) if os.path.isdir(d))
    if a.list or not backups:
        print("백업 목록:" if backups else "백업이 없습니다.")
        for d in backups:
            print("  ", os.path.basename(d), len(os.listdir(d)), "개 파일")
        return 0
    src_dir = os.path.join(BACKUP_ROOT, a.name) if a.name else backups[-1]
    if not os.path.isdir(src_dir):
        print("백업 폴더 없음:", src_dir)
        return 1
    orig = original_paths()
    files = [f for f in os.listdir(src_dir) if f in orig]
    close_if_open([orig[f] for f in files])
    for f in files:
        shutil.copy2(os.path.join(src_dir, f), orig[f])
        log(f"되돌림: {orig[f]}  ← {os.path.basename(src_dir)}")
    log(f"되돌리기 완료: {len(files)}개 파일")
    return 0


if __name__ == "__main__":
    sys.exit(main())
