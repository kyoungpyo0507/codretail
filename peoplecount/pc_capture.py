"""엑셀 표를 그림(PNG)으로 저장 - 주간 보고 캡쳐 대신.

  1.png : weekly 시트 G2:Q7 (요일별 1F/2F · 입점율 · 전년비 · 합계/평균/대비)
  2.png : heatmap 시트 A2:P9 (이번 주 시간대별 히트맵)
파일 이름: 2.WEEKLY\\YYMM Nth1.png / Nth2.png  (주차 = 그 주 목요일이 속한 달의 몇째 주)
"""
import datetime as dt
import time
from pathlib import Path

WEEKLY_DIR = Path(r"C:\Users\PCuser\OneDrive\문서\COD\2. REPORT\2.WEEKLY")
SHOTS = [("1", "weekly", "G2:Q7"), ("2", "heatmap", "A2:P9")]
ORD = {1: "1st", 2: "2nd", 3: "3rd"}


def week_name(monday):
    th = monday + dt.timedelta(days=3)
    n = (th.day - 1) // 7 + 1
    return f"{th:%y%m} {ORD.get(n, f'{n}th')}"


def export_range(wb, sheet, addr, path, tries=4):
    """범위를 화면에 보이는 모양 그대로 PNG로 저장 (그림 복사 → 임시 차트에 붙여 내보내기)"""
    ws = wb.Worksheets(sheet)
    rng = ws.Range(addr)
    was_saved = wb.Saved
    last = None
    for _ in range(tries):
        co = None
        try:
            rng.CopyPicture(1, 2)                       # xlScreen, xlBitmap
            co = ws.ChartObjects().Add(rng.Left, rng.Top, rng.Width, rng.Height)
            co.Activate()
            co.Chart.ChartArea.Format.Line.Visible = False
            time.sleep(0.3)
            co.Chart.Paste()
            time.sleep(0.3)
            co.Chart.Export(str(path), "PNG")
            if Path(path).exists() and Path(path).stat().st_size > 2000:
                return path
        except Exception as e:
            last = e
        finally:
            if co is not None:
                co.Delete()
            wb.Saved = was_saved                        # 임시 차트 때문에 '바뀜' 표시가 남지 않게
        time.sleep(0.8)
    raise RuntimeError(f"{sheet}!{addr} 그림 저장 실패: {last}")


MONTH_DIR = Path(r"C:\Users\PCuser\OneDrive\문서\COD\2. REPORT\3.MONTHLY")


def save_month_heatmap(wb, first, folder=MONTH_DIR, overwrite=False, log=print):
    """heatmap (2) 시트(그 달)를 'YYMM 히트맵.png'로 저장. 범위: 제목·시간 머리 2줄 + 그 달 날짜 줄."""
    nxt = (first.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
    ndays = (nxt - first).days
    p = Path(folder) / f"{first:%y%m} 히트맵.png"
    if p.exists() and not overwrite:
        log(f"  캡쳐 건너뜀 (이미 있음): {p.name}")
        return []
    export_range(wb, "heatmap (2)", f"A1:P{2 + ndays}", p)
    log(f"  ▶ 월간 히트맵 캡쳐 저장: {p.name}")
    return [p.name]


def save_week(wb, monday, folder=WEEKLY_DIR, overwrite=False, log=print):
    """heatmap 위 칸이 monday 주일 때 두 장 저장. 이미 있으면 건너뜀."""
    base = week_name(monday)
    saved = []
    for suffix, sheet, addr in SHOTS:
        p = Path(folder) / f"{base}{suffix}.png"
        if p.exists() and not overwrite:
            log(f"  캡쳐 건너뜀 (이미 있음): {p.name}")
            continue
        export_range(wb, sheet, addr, p)
        saved.append(p.name)
    if saved:
        log(f"  ▶ 주간 캡쳐 저장: {', '.join(saved)}")
    return saved
