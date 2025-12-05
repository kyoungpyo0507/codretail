"""
각 매장 '2026' 폴더의 xls 파일을 같은 매장의 'raw' 폴더 바로 아래로 옮김.
(아이콘에서는 다운로드·새로고침·이어 붙이기가 모두 성공했을 때만 실행)

  python move_to_raw.py                # 전체 매장
  python move_to_raw.py --stores 1,2   # 일부 매장
raw 에 같은 이름 파일이 있으면: 내용이 똑같으면 원본만 정리, 다르면 옮기지 않고 알려줌 (덮어쓰지 않음).
파일이 잠겨 있으면(원드라이브·엑셀) 3초 간격으로 10번까지 다시 시도하고, 안 되면 그 파일만 건너뜀.
"""
import argparse
import filecmp
import os
import sys
import time

from oakley_sales_flow import BASE_DIR, log, select_folders


def move_store(base, folder, year):
    src = os.path.join(base, folder, year)
    dst = os.path.join(base, folder, "raw")
    if not os.path.isdir(src):
        log(f"건너뜀 [{folder}]: '{year}' 폴더 없음")
        return 0, 0
    os.makedirs(dst, exist_ok=True)
    moved = kept = 0
    for name in sorted(os.listdir(src)):
        if not name.lower().endswith(".xls"):
            continue
        source, target = os.path.join(src, name), os.path.join(dst, name)
        if os.path.exists(target):
            if filecmp.cmp(source, target, shallow=False):
                # 지난번에 복사만 되고 원본이 남은 경우 → 원본만 지워서 이동 마무리
                if retry(lambda: os.remove(source)):
                    moved += 1
                    log(f"  [{folder}] raw에 같은 {name} 있음 → {year} 폴더의 원본 정리")
                    continue
            else:
                log(f"  [{folder}] raw에 내용이 다른 {name} 있음 — 옮기지 않음 (확인 필요)")
            kept += 1
            continue
        # 같은 드라이브 안 이동(이름 바꾸기)이라 복사 없이 한 번에 옮겨짐.
        # 원드라이브 동기화·엑셀이 잠깐 잡고 있으면 기다렸다 다시 시도
        if retry(lambda: os.rename(source, target)):
            moved += 1
            log(f"  [{folder}] {year}\\{name} → raw\\{name}")
        else:
            kept += 1
            log(f"  [{folder}] {name} 이(가) 계속 사용 중이라 옮기지 못함 — 다음 실행 때 다시 시도")
    return moved, kept


def retry(fn, tries=10, wait=3):
    for i in range(tries):
        try:
            fn()
            return True
        except PermissionError:
            time.sleep(wait)
    return False


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--stores", default=None)
    p.add_argument("--year", default="2026")
    p.add_argument("--base", default=BASE_DIR, help="시험용: 다른 기준 폴더")
    a = p.parse_args()
    total = left = 0
    for folder in select_folders(a.stores):
        m, k = move_store(a.base, folder, a.year)
        total += m
        left += k
    log(f"raw 이동: {total}개 옮김" + (f", {left}개는 이미 있어서 남겨둠" if left else ""))
    return 1 if left else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (RuntimeError, ValueError, OSError) as e:
        log(f"중단: {e}")
        sys.exit(1)
