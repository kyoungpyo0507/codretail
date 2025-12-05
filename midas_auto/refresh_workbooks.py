"""
매장별 '[매장] 2026.xlsx' 열기 → 모두 새로고침 → 저장 (창은 열어둠)

사용 예:
  python refresh_workbooks.py                 # 7개 매장 전체
  python refresh_workbooks.py --stores 잠실,부산
  python refresh_workbooks.py --close         # 저장 후 닫기
"""
import argparse
import datetime as dt
import glob
import os
import sys
import time

import pythoncom
import win32com.client as win32

from oakley_sales_flow import BASE_DIR, log, select_folders


def find_workbook(folder):
    hits = [f for f in glob.glob(os.path.join(BASE_DIR, folder, "* 2026.xlsx"))
            if not os.path.basename(f).startswith("~$")]
    return hits[0] if hits else None


def get_excel():
    try:
        xl = win32.GetActiveObject("Excel.Application")
    except pythoncom.com_error:
        xl = win32.Dispatch("Excel.Application")
    xl.Visible = True
    return xl


def table_summary(wb):
    """첫 번째 표의 행 수와 날짜 범위"""
    for ws in wb.Worksheets:
        for lo in ws.ListObjects:
            rows = lo.ListRows.Count
            dates = set()
            if rows:
                try:
                    body = lo.ListColumns("날짜").DataBodyRange.Value
                    body = body if isinstance(body, tuple) else ((body,),)
                    dates = {v[0].strftime("%Y-%m-%d") for v in body if v[0] is not None}
                except Exception:
                    pass
            return rows, sorted(dates)
    return 0, []


def refresh(xl, path, close):
    name = os.path.basename(path)
    wb = None
    for w in xl.Workbooks:  # 원드라이브 파일은 FullName 이 https 주소라 이름으로 비교
        if w.Name.lower() == name.lower():
            wb = w
            break
    if wb is None:
        wb = xl.Workbooks.Open(path, UpdateLinks=0)
    # 백그라운드 새로고침을 끄고 동기식으로 새로고침 (끝날 때까지 기다림)
    for c in wb.Connections:
        try:
            c.OLEDBConnection.BackgroundQuery = False
        except Exception:
            pass
    t = time.time()
    wb.RefreshAll()
    xl.CalculateUntilAsyncQueriesDone()
    rows, dates = table_summary(wb)
    wb.Save()
    if rows:
        log(f"새로고침 {name}: {rows}행, 날짜 {', '.join(dates)} ({time.time() - t:.0f}초)")
    else:
        log(f"새로고침 {name}: 0행 — 매출 없음 ({time.time() - t:.0f}초)")
    if close:
        wb.Close(SaveChanges=False)
    return rows, dates


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--stores", default=None)
    p.add_argument("--close", action="store_true", help="저장 후 파일 닫기")
    a = p.parse_args()
    folders = select_folders(a.stores)

    xl = get_excel()
    failed = []
    for folder in folders:
        path = find_workbook(folder)
        if not path:
            log(f"실패 [{folder}]: '* 2026.xlsx' 파일 없음")
            failed.append(folder)
            continue
        try:
            refresh(xl, path, a.close)
        except Exception as e:
            log(f"실패 [{folder}] 새로고침: {e}")
            failed.append(folder)
    log(f"새로고침 완료: 성공 {len(folders) - len(failed)}, 실패 {len(failed)}")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
