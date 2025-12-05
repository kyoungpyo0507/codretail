r"""
1) 매장별 '[매장] 2026.xlsx' : '2026' 시트 표(A~O) 값 → '2026값' 시트 맨 아래에 이어 붙이기
2) '0.2026 전매장 보고용.xlsx' : 위에서 붙인 7개 매장 값 → '2026' 시트 표 맨 아래에 이어 붙이기

- 실행 전 8개 파일을 backup\YYYYMMDD_HHMMSS\ 에 복사 (restore_backup.py 로 되돌리기)
- 이미 붙어 있는 날짜(보고용은 매장+날짜)는 빼고 새 날짜 행만 붙임 (중복 방지)
- 값만 붙이고 서식은 바로 위 행과 같게 맞춤 (수식·피벗 제외)

사용 예:
  python append_values.py
  python append_values.py --stores 1,2
"""
import argparse
import datetime as dt
import glob
import os
import shutil
import sys
import time

import pythoncom
import win32com.client as win32

from oakley_sales_flow import BASE_DIR, log, select_folders

REPORT_PATH = os.path.join(BASE_DIR, "0.2026 전매장 보고용.xlsx")
SRC_SHEET, DST_SHEET, REPORT_SHEET = "2026", "2026값", "2026"
NCOL = 15  # A~O (매장 ~ 순수매출)
BACKUP_ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "backup")
XL_UP = -4162
XL_PASTE_VALUES = -4163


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


def find_open(xl, path):
    """이미 열린 워크북 찾기 (원드라이브 파일은 FullName 이 https 주소라 이름으로 비교)"""
    name = os.path.basename(path).lower()
    for w in xl.Workbooks:
        if w.Name.lower() == name:
            return w
    return None


def open_wb(xl, path, timeout=60):
    """열려 있으면 그대로, 아니면 열기. 큰 파일은 다 열리기 전에 시트에 접근하면 오류가 나므로
    시트 목록을 읽을 수 있을 때까지 기다림"""
    if find_open(xl, path) is None:
        xl.Workbooks.Open(path, UpdateLinks=0)
    end = time.time() + timeout
    while True:
        w = find_open(xl, path)
        try:
            if w is not None and w.Worksheets.Count > 0:
                return w
        except Exception:
            pass
        if time.time() > end:
            raise RuntimeError(f"엑셀에서 파일을 열지 못함: {os.path.basename(path)}")
        time.sleep(1)


def backup(paths):
    d = os.path.join(BACKUP_ROOT, dt.datetime.now().strftime("%Y%m%d_%H%M%S"))
    os.makedirs(d)
    for p in paths:
        shutil.copy2(p, os.path.join(d, os.path.basename(p)))
    log(f"백업: {d} ({len(paths)}개 파일)")
    return d


def blocks(idx):
    """[3,4,5,9,10] → [(3,3), (9,2)]  연속된 행 묶음 (시작, 개수)"""
    out = []
    for i in idx:
        if out and i == out[-1][0] + out[-1][1]:
            out[-1] = (out[-1][0], out[-1][1] + 1)
        else:
            out.append((i, 1))
    return out


def paste_values_below(xl, src_ws, src_rows, src_col, dst_ws, dst_row, dst_col):
    """src_ws 의 src_rows(행 번호 목록, A~O 15열)를 복사 → dst_ws(dst_row, dst_col)부터 '값 붙여넣기'.
    손으로 하는 '복사 → 값 붙여넣기'와 같음 (날짜·글자 형식이 바뀌지 않음).
    붙인 뒤 숫자 서식은 바로 위 행과 같게 맞춤. 붙인 행 수를 돌려줌."""
    r = dst_row
    for start, cnt in blocks(sorted(src_rows)):
        src_ws.Range(src_ws.Cells(start, src_col), src_ws.Cells(start + cnt - 1, src_col + NCOL - 1)).Copy()
        dst_ws.Cells(r, dst_col).PasteSpecial(Paste=XL_PASTE_VALUES)
        xl.CutCopyMode = False
        r += cnt
    n = r - dst_row
    match_formats_above(dst_ws, dst_row, dst_col, n)
    return n


def match_formats_above(ws, row, col, n):
    """row~row+n-1 행의 숫자 서식을 열마다 바로 위(row-1) 행과 같게 (클립보드 사용 안 함)"""
    if row <= 2:
        return
    for c in range(col, col + NCOL):
        fmt = ws.Cells(row - 1, c).NumberFormat
        ws.Range(ws.Cells(row, c), ws.Cells(row + n - 1, c)).NumberFormat = fmt


def last_row(ws):
    return ws.Cells(ws.Rows.Count, 1).End(XL_UP).Row


def date_key(v):
    return v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else str(v)


def keys_in_range(ws, first, last, with_store=False):
    """first~last 행의 (매장,)날짜 집합"""
    if last < first:
        return set()
    vals = ws.Range(ws.Cells(first, 1), ws.Cells(last, 2)).Value
    if with_store:
        return {(r[0], date_key(r[1])) for r in vals if r[1] is not None}
    return {date_key(r[1]) for r in vals if r[1] is not None}


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--stores", default=None)
    a = p.parse_args()
    folders = select_folders(a.stores)

    paths = {f: find_workbook(f) for f in folders}
    missing = [f for f, pth in paths.items() if not pth]
    if missing:
        raise RuntimeError(f"'* 2026.xlsx' 파일 없음: {missing}")
    if not os.path.exists(REPORT_PATH):
        raise RuntimeError(f"보고용 파일 없음: {REPORT_PATH}")

    xl = get_excel()
    # 열려 있는데 저장 안 된 변경이 있으면 백업이 실제 상태와 달라지므로 먼저 저장
    for pth in list(paths.values()) + [REPORT_PATH]:
        w = find_open(xl, pth)
        if w is not None and not w.Saved:
            w.Save()
    backup_dir = backup(list(paths.values()) + [REPORT_PATH])

    # 1) 매장별 2026 → 2026값
    appended = []  # (매장폴더, 2026값 시트, 붙인 시작행, 행수) — 보고용에 붙일 원본
    for folder, pth in paths.items():
        wb = open_wb(xl, pth)
        res = append_store(xl, wb, folder)
        if res:
            wb.Save()
            appended.append((folder,) + res)

    # 2) 보고용 '2026' 시트 표 아래로
    if not appended:
        log("보고용: 새로 붙인 매장이 없어 건너뜀")
    else:
        rwb = open_wb(xl, REPORT_PATH)
        append_report(xl, rwb, appended)
        rwb.Save()
        log(f"되돌리려면: python restore_backup.py  (백업 {os.path.basename(backup_dir)})")

    # 3) 매장 엑셀은 닫고 전매장 보고용만 열어둠
    close_stores(xl, paths)
    return 0


def close_stores(xl, paths):
    """매장 워크북(* 2026.xlsx)만 닫음. 저장 안 된 변경이 있으면 닫지 않고 알려줌 (내용을 잃지 않게)"""
    closed, left = [], []
    for folder, pth in paths.items():
        w = find_open(xl, pth)
        if w is None:
            continue
        if w.Saved:
            w.Close(SaveChanges=False)
            closed.append(os.path.basename(pth))
        else:
            left.append(os.path.basename(pth))
    if closed:
        log(f"엑셀 닫음: {', '.join(closed)} (전매장 보고용은 열어둠)")
    if left:
        log(f"저장 안 된 변경이 있어 열어둠: {', '.join(left)}")


def append_store(xl, wb, folder):
    """'2026' 표에서 '2026값'에 아직 없는 날짜 행만 복사 → '2026값' 맨 아래에 값 붙여넣기.
    붙였으면 (2026값 시트, 시작행, 행수), 없으면 None"""
    src = wb.Worksheets(SRC_SHEET)
    dst = wb.Worksheets(DST_SHEET)
    lo = src.ListObjects(1)
    n = lo.ListRows.Count
    if n == 0:
        log(f"매출 없음 [{folder}]: '{SRC_SHEET}' 시트가 비어 있어 붙일 행 없음 (정상)")
        return None
    r0, c0 = lo.DataBodyRange.Row, lo.DataBodyRange.Column
    body = src.Range(src.Cells(r0, c0), src.Cells(r0 + n - 1, c0 + NCOL - 1)).Value
    last = last_row(dst)
    have = keys_in_range(dst, 2, last)
    new_idx = [r0 + i for i, r in enumerate(body) if r[1] is not None and date_key(r[1]) not in have]
    skipped = sorted({date_key(r[1]) for r in body if r[1] is not None} & have)
    if skipped:
        log(f"  [{folder}] 이미 있는 날짜는 건너뜀: {', '.join(skipped)}")
    if not new_idx:
        log(f"건너뜀 [{folder}]: 새로 붙일 날짜 없음")
        return None
    cnt = paste_values_below(xl, src, new_idx, c0, dst, last + 1, 1)
    new_dates = sorted({date_key(body[i - r0][1]) for i in new_idx})
    log(f"붙임 [{folder}] {wb.Name}: {DST_SHEET} {last + 1}~{last + cnt}행 "
        f"({cnt}행, 날짜 {', '.join(new_dates)})")
    return dst, last + 1, cnt


def append_report(xl, rwb, appended):
    """매장별 '2026값'에 방금 붙인 행을 복사 → 보고용 '2026' 표 맨 아래에 값 붙여넣기
    (보고용에 이미 있는 매장+날짜 행은 제외)"""
    rws = rwb.Worksheets(REPORT_SHEET)
    rlo = rws.ListObjects(1)
    existing = keys_in_range(rws, 2, last_row(rws), with_store=True)
    total = 0
    for folder, dst, start, n in appended:
        vals = dst.Range(dst.Cells(start, 1), dst.Cells(start + n - 1, 2)).Value
        idx = [start + i for i, r in enumerate(vals) if (r[0], date_key(r[1])) not in existing]
        if not idx:
            log(f"보고용 건너뜀 [{folder}]: 이미 같은 매장·날짜 데이터가 있음")
            continue
        rlast = rlo.Range.Row + rlo.Range.Rows.Count - 1
        cnt = paste_values_below(xl, dst, idx, 1, rws, rlast + 1, rlo.Range.Column)
        rlo.Resize(rws.Range(rlo.Range.Cells(1, 1),
                             rws.Cells(rlast + cnt, rlo.Range.Column + rlo.Range.Columns.Count - 1)))
        log(f"보고용 붙임 [{folder}]: {rlast + 1}~{rlast + cnt}행 ({cnt}행)")
        existing |= {(r[0], date_key(r[1])) for r in vals}
        total += cnt
    log(f"보고용: {total}행 추가, 표 끝 {rlo.Range.Row + rlo.Range.Rows.Count - 1}행")


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (RuntimeError, ValueError) as e:
        log(f"중단: {e}")
        sys.exit(1)
