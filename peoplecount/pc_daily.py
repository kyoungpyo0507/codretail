"""피플카운팅 RAW 엑셀에 어제까지 빠진 날짜를 카메라 값으로 채운다.

사용: py -3 pc_daily.py [--test] [--until YYYY-MM-DD]
  --test : 열린 엑셀 창에만 넣고 저장하지 않음
"""
import argparse
import datetime as dt
import shutil
import sys
from pathlib import Path

import win32com.client as win32

import pc_capture
import sunapi

HERE = Path(__file__).parent
XLSX = Path(r"C:\Users\PCuser\OneDrive\문서\COD\2. REPORT\1.PC\1. 피플카운팅 RAW.xlsx")
HOURS = range(10, 23)          # 10시 ~ 22시 (엑셀 C~O열)
EPOCH = dt.date(1899, 12, 30)


def serial(d):
    return (d - EPOCH).days


def from_serial(v):
    return EPOCH + dt.timedelta(days=int(v))


def get_workbook():
    try:
        xl = win32.GetObject(Class="Excel.Application")
    except Exception:
        xl = win32.Dispatch("Excel.Application")
        xl.Visible = True
    for wb in xl.Workbooks:
        if wb.Name == XLSX.name:          # 원드라이브 파일은 FullName이 https라 Name으로 찾음
            return xl, wb, True
    return xl, xl.Workbooks.Open(str(XLSX)), False


def find_row(ws, day, first, last, col_b=None):
    s = serial(day)
    vals = ws.Range(ws.Cells(first, 1), ws.Cells(last, 2)).Value2
    for i, (a, b) in enumerate(vals):
        if isinstance(a, float) and int(a) == s and (col_b is None or b == col_b):
            return first + i
    return None


def find_heat_row(ws, day):
    """heat 시트에서 그 날짜 IN 줄. 미리 만든 줄이 모자라면 마지막 두 줄(IN/OUT)을 복사해 늘린다."""
    for _ in range(400):
        last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        r = find_row(ws, day, 3, last, "IN")
        if r is not None:
            return r
        if from_serial(ws.Cells(last, 1).Value2) >= day:
            return None
        ws.Range(ws.Cells(last - 1, 1), ws.Cells(last, 16)).Copy(ws.Cells(last + 1, 1))
        ws.Range(ws.Cells(last + 1, 3), ws.Cells(last + 2, 15)).ClearContents()
    return None


def last_filled_heat(ws):
    last = ws.Cells(ws.Rows.Count, 3).End(-4162).Row   # xlUp
    while last > 2 and ws.Cells(last, 2).Value != "IN":
        last -= 1
    return from_serial(ws.Cells(last, 1).Value2)


def put_row(ws, row, values):
    ws.Range(ws.Cells(row, 3), ws.Cells(row, 15)).Value = [values]


KR_WD = "월화수목금토일"


def pc1_text(day):
    return f"{day:%y.%m.%d}({KR_WD[day.weekday()]})"


def pc1_table(ws):
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    return last, ws.Range(ws.Cells(1, 1), ws.Cells(last, 8)).Value


def pc1_row(ws, day):
    key = pc1_text(day)
    last, vals = pc1_table(ws)
    for i, row in enumerate(vals):
        if row[0] == key:
            return i + 1
    return None


def pc1_last_filled(ws):
    last, vals = pc1_table(ws)
    for i in range(last - 1, 0, -1):
        if vals[i][1] not in (None, ""):
            a = vals[i][0]                       # '26.12.07(월)'
            return dt.datetime.strptime(a[:8], "%y.%m.%d").date()
    raise RuntimeError("PC1 시트에 입력된 날짜가 없음")


PC1_FORMATS = {2: "#,##0", 3: "#,##0", 4: "0%", 5: "#,##0"}   # 기존 줄과 같은 표시 형식


def pc1_format(ws, r):
    for c, fmt in PC1_FORMATS.items():
        ws.Cells(r, c).NumberFormat = fmt


def fill_weekends(ws, log):
    """PC1: 일요일 줄의 G(1F 주말)·H(2F 주말)이 비어 있으면 토+일 합으로 채움."""
    last, vals = pc1_table(ws)
    done = []
    for i in range(2, last):
        a, b, c, g = vals[i][0], vals[i][1], vals[i][2], vals[i][6]
        if not str(a).endswith("(일)") or b in (None, "") or g not in (None, ""):
            continue
        pb, pcv = vals[i - 1][1], vals[i - 1][2]
        if not str(vals[i - 1][0]).endswith("(토)") or pb in (None, ""):
            continue
        ws.Range(ws.Cells(i + 1, 7), ws.Cells(i + 1, 8)).Value = [[int(pb) + int(b), int(pcv) + int(c)]]
        done.append(a)
    if done:
        log(f"  ▶ PC1 주말 합계 채움: {', '.join(done)}")


def week_label(monday):
    """그 주 목요일이 속한 달의 몇째 주: 11/30~12/6 주 → '12-1'"""
    th = monday + dt.timedelta(days=3)
    return f"{th.month}-{(th.day - 1) // 7 + 1}"


def floor_day(cams, day):
    """(1층 IN 10~22시, 1층 OUT, 2층 IN) 리스트"""
    f1, _ = cams["1F"].search_day(day.isoformat())
    f2, _ = cams["2F"].search_day(day.isoformat())
    return ([f1["in"][h] for h in HOURS], [f1["out"][h] for h in HOURS],
            [f2["in"][h] for h in HOURS], f1, f2)


def roll_week(hm, wk, monday, cams, log):
    """heatmap: 위 칸(이번 주) → 아래 칸(지난주), 위 칸은 새 주로 비움.
    weekly: 이번 주 숫자 비우고, 지난해 칸은 작년 같은 요일(364일 전) 카메라 값으로 채움."""
    # 날짜는 직렬 숫자로 넣음 (pywin32 날짜 시간대 문제 피함)
    hm.Range("A12").Value = week_label(from_serial(hm.Range("A3").Value2))
    hm.Range("A13:A19").Value2 = hm.Range("A3:A9").Value2
    hm.Range("C13:O19").Value2 = hm.Range("C3:O9").Value2
    hm.Range("A2").Value = week_label(monday)
    hm.Range("A3:A9").Value2 = [[float(serial(monday + dt.timedelta(days=i)))] for i in range(7)]
    hm.Range("C3:O9").ClearContents()
    wk.Range("B3:D9").ClearContents()
    rows = []
    for i in range(7):
        ly = monday + dt.timedelta(days=i - 364)
        in1, _, in2, *_ = floor_day(cams, ly)
        s1, s2 = sum(in1), sum(in2)
        rows.append([float(serial(ly)), s1, s2, round(s2 / s1, 2) if s1 else 0])
    wk.Range("A14:D20").Value2 = rows
    log(f"  ▶ 새 주 넘김: {week_label(monday)} ({monday} ~ {monday + dt.timedelta(days=6)}), "
        f"지난해 {monday - dt.timedelta(days=364)} 주 채움")


def roll_month(hm2, first, log):
    """heatmap (2): 제목·날짜를 새 달로, 숫자 비움. 31일 안 되는 달은 남는 줄 날짜 비움."""
    hm2.Range("A1").Value = f"{first:%y}년{first.month}월"
    nxt = (first.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
    ndays = (nxt - first).days
    hm2.Range("A3:A33").Value2 = [[float(serial(first + dt.timedelta(days=i)))] if i < ndays else [None]
                                  for i in range(31)]
    hm2.Range("C3:O33").ClearContents()
    log(f"  ▶ 새 달 넘김: heatmap (2) → {first:%y}년{first.month}월")


def _noop(*a, **k):
    pass


def run(until=None, test=False, log=print, step=_noop):
    """카메라 → 엑셀 → (저장) → 구글 시트. step(key, state, text): key=camera/excel/input/save/gsheet,
    state=run/ok/fail/skip. 반환: 0 성공, 1 실패 있음."""
    until = until or dt.date.today() - dt.timedelta(days=1)

    step("camera", "run", "1F·2F 카메라 연결")
    cfg = sunapi.load_config()
    cams = {fl: sunapi.Camera(cfg[fl]["host"], cfg[fl]["user"], cfg[fl]["password"]) for fl in ("1F", "2F")}
    try:
        for fl, cam in cams.items():
            cam.get("eventsources", "peoplecount", "view")
    except Exception as e:
        step("camera", "fail", f"카메라 연결 실패: {e}")
        raise
    step("camera", "ok", "1F·2F 카메라 연결됨")

    step("excel", "run", "엑셀 여는 중")
    xl, wb, was_open = get_workbook()
    heat = wb.Worksheets("heat")
    hm = wb.Worksheets("heatmap")
    hm2 = wb.Worksheets("heatmap (2)")
    wk = wb.Worksheets("weekly")
    pc1 = wb.Worksheets("PC1")
    heat_start = last_filled_heat(heat) + dt.timedelta(days=1)
    pc1_start = pc1_last_filled(pc1) + dt.timedelta(days=1)
    start = min(heat_start, pc1_start)
    step("excel", "ok", f"엑셀 열림 · {start - dt.timedelta(days=1):%m/%d}까지 입력돼 있음")

    problems, captured = [], []
    if start > until:
        log(f"이미 {start - dt.timedelta(days=1)}까지 입력돼 있어요. 할 일 없음.")
        fill_weekends(pc1, log)
        step("input", "skip", "새로 넣을 날짜 없음")
        step("capture", "skip", "캡쳐: 일요일·말일분 없음")
    else:
        days = [start + dt.timedelta(days=i) for i in range((until - start).days + 1)]
        log(f"입력할 날짜: {days[0]} ~ {days[-1]} ({len(days)}일)")
        bdir = HERE / "backup"
        bdir.mkdir(exist_ok=True)
        bak = bdir / f"{XLSX.stem}_{dt.datetime.now():%Y%m%d_%H%M%S}{XLSX.suffix}"
        shutil.copy2(XLSX, bak)
        log(f"백업: {bak.name}")

        for n, day in enumerate(days, 1):
            d = day.isoformat()
            step("input", "run", f"엑셀 입력 {n}/{len(days)} · {day:%m/%d}({KR_WD[day.weekday()]})")
            in1, out1, in2, f1, f2 = floor_day(cams, day)
            extra = sum(f1["in"]) - sum(in1)
            if extra:
                problems.append(f"{d}: 1층 10~22시 밖 입점 {extra}명은 엑셀에 안 들어감")
            out2 = sum(f2["out"][h] for h in HOURS)
            s1, s2 = sum(in1), sum(in2)

            if day >= pc1_start:
                r = pc1_row(pc1, day)
                if r is None:
                    problems.append(f"{d}: PC1 시트에 날짜 줄 없음")
                else:
                    pc1.Range(pc1.Cells(r, 2), pc1.Cells(r, 6)).Value = \
                        [[s1, s2, round(s2 / s1, 2) if s1 else 0, sum(out1), out2]]
                    pc1_format(pc1, r)
            if day < heat_start:
                log(f"  {day:%m/%d}({KR_WD[day.weekday()]}) PC1만 · 1F {s1:,} / 2F {s2:,}")
                continue

            r = find_heat_row(heat, day)
            if r is None:
                problems.append(f"{d}: heat 시트에 날짜 줄 없음 → 중단")
                break
            put_row(heat, r, in1)
            put_row(heat, r + 1, out1)

            r = find_row(hm, day, 3, 9)
            if r is None and day > from_serial(hm.Range("A9").Value2):
                roll_week(hm, wk, day - dt.timedelta(days=day.weekday()), cams, log)
                r = find_row(hm, day, 3, 9)
            if r is None:
                problems.append(f"{d}: heatmap 이번 주 칸에 날짜 없음 → heatmap·weekly 건너뜀")
            else:
                put_row(hm, r, in1)

            r = find_row(hm2, day, 3, 33)
            base = from_serial(hm2.Range("A3").Value2)
            if r is None and (day.year, day.month) > (base.year, base.month):
                roll_month(hm2, day.replace(day=1), log)
                r = find_row(hm2, day, 3, 33)
            if r is None:
                problems.append(f"{d}: heatmap (2)에 날짜 없음 → 건너뜀")
            else:
                put_row(hm2, r, in1)
                # 말일분까지 들어가 한 달이 끝나면, 다음 달로 넘어가기 전에 월간 히트맵 캡쳐
                if (day + dt.timedelta(days=1)).day == 1 and not test:
                    step("capture", "run", f"월간 히트맵 캡쳐 {day:%y%m}")
                    try:
                        got = pc_capture.save_month_heatmap(wb, day.replace(day=1), log=log)
                        captured.append(f"{day:%y%m} 히트맵" + ("" if got else " (이미 있음)"))
                    except Exception as e:
                        problems.append(f"{d}: 월간 히트맵 캡쳐 실패 → 직접 캡쳐해주세요 ({e})")

            r = find_row(wk, day, 3, 9)
            if r is not None:
                wk.Range(wk.Cells(r, 2), wk.Cells(r, 4)).Value = [[s1, s2, round(s2 / s1, 2) if s1 else 0]]
            log(f"  {day:%m/%d}({KR_WD[day.weekday()]}) 1F IN {s1:,} · OUT {sum(out1):,} · 2F IN {s2:,}")

            # 일요일분까지 들어가 한 주가 끝나면, 다음 주로 넘어가기 전에 주간 캡쳐 두 장 저장
            if day.weekday() == 6 and not test:
                monday = day - dt.timedelta(days=6)
                if from_serial(hm.Range("A3").Value2) == monday:
                    step("capture", "run", f"주간 캡쳐 {pc_capture.week_name(monday)}")
                    try:
                        hm.Range("A2").Value = week_label(monday)     # 캡쳐에 찍히는 주차 이름표
                        got = pc_capture.save_week(wb, monday, log=log)
                        captured.append(pc_capture.week_name(monday) + ("" if got else " (이미 있음)"))
                    except Exception as e:
                        problems.append(f"{d}: 주간 캡쳐 실패 → 직접 캡쳐해주세요 ({e})")

        fill_weekends(pc1, log)
        for p in problems:
            log("  ! " + p)
        cap_fail = [p for p in problems if "캡쳐" in p]
        if captured or cap_fail:
            step("capture", "fail" if cap_fail else "ok",
                 "캡쳐 실패" if cap_fail else f"캡쳐 저장 · {', '.join(captured)}")
        else:
            step("capture", "skip", "캡쳐: 일요일·말일분 없음")
        data_probs = [p for p in problems if "캡쳐" not in p]
        step("input", "fail" if data_probs else "ok",
             f"엑셀 입력 {days[0]:%m/%d}~{days[-1]:%m/%d}" + (f" · 확인할 것 {len(data_probs)}개" if data_probs else ""))

    if test:
        step("save", "skip", "테스트: 저장 안 함")
        step("gsheet", "skip", "테스트: 구글 시트 안 보냄")
        step("weather", "skip", "테스트: 기온 안 넣음")
        return 1 if problems else 0

    step("save", "run", "엑셀 저장 중")
    wb.Save()
    step("save", "ok", "엑셀 저장됨")

    step("gsheet", "run", "구글 시트 PC01 반영 중")
    import pc_gsheet
    try:
        pc_gsheet.push(wb, log=log)
        step("gsheet", "ok", "구글 시트 PC01 반영됨")
        gs_ok = True
    except Exception as e:
        log(f"  ! 구글 시트는 못 보냄: {e}")
        step("gsheet", "fail", "구글 시트 못 보냄 (엑셀은 저장됨)")
        gs_ok = False

    step("weather", "run", "기상청 기온 → 구글 시트 기온 탭")
    try:
        res = pc_gsheet.push_temps(log=log)
        step("weather", "ok" if res.get("updated") else "skip",
             "기온 탭 반영됨" if res.get("updated") else "기온 탭: 새로 넣을 날짜 없음")
        wx_ok = True
    except Exception as e:
        log(f"  ! 기온은 못 넣음: {e}")
        step("weather", "fail", "기온 탭 못 넣음")
        wx_ok = False
    return 1 if problems or not gs_ok or not wx_ok else 0


def write_last_run(ok, took=""):
    (HERE / "last_run.txt").write_text(f"{dt.datetime.now():%Y-%m-%d %H:%M} / {'완료' if ok else '실패 있음'}"
                                       + (f" / {took}" if took else "") + "\n", encoding="utf-8")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--test", action="store_true")
    ap.add_argument("--until")
    args = ap.parse_args()
    until = dt.date.fromisoformat(args.until) if args.until else None
    rc = run(until, args.test)
    if args.test:
        print("테스트 모드: 저장하지 않았어요. 엑셀 창에서 확인하세요.")
    return rc


if __name__ == "__main__":
    sys.exit(main())
