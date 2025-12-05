"""'26' 시트 서식을 본떠 '27' 시트(2027년 달력)를 만든다.
사용: python build_2027.py <엑셀 경로> [--save]
"""
import sys, datetime as dt, calendar, os
import win32com.client as win32

YEAR = 2027
TITLE = "2027 丁未年"
FLAG_DIR = r"C:\Users\PCuser\OneDrive\문서\COD\공휴일"
D = lambda m, d: dt.date(YEAR, m, d)

# 한국 공휴일: 날짜 칸에 '이름 DD' 빨간 글씨
KR = {
    D(1,1): "신정", D(2,6): "설 연휴", D(2,7): "설날", D(2,8): "설 연휴", D(2,9): "대체 휴일",
    D(3,1): "삼일절", D(5,1): "노동절", D(5,3): "대체 휴일", D(5,5): "어린이 날",
    D(5,13): "석가탄신일", D(6,6): "현충일", D(7,17): "제헌절", D(7,19): "대체 휴일",
    D(8,15): "광복절", D(8,16): "대체 휴일", D(9,14): "추석 연휴", D(9,15): "추석",
    D(9,16): "추석 연휴", D(10,3): "개천절", D(10,4): "대체 휴일", D(10,9): "한글날",
    D(10,11): "대체 휴일", D(12,25): "성탄절", D(12,27): "대체 휴일",
}

# 해외 공휴일: (국가, 시작, 끝, 이름)
H = [
    ("CN",D(1,1),D(1,3),"신정"), ("CN",D(2,5),D(2,13),"설 연 휴"), ("CN",D(4,3),D(4,5),"청명절"),
    ("CN",D(5,1),D(5,5),"노동절"), ("CN",D(6,9),D(6,9),"단오절"), ("CN",D(9,15),D(9,15),"추석"),
    ("CN",D(10,1),D(10,7),"국경절 01~07"),
    ("JP",D(1,1),D(1,1),"신정"), ("JP",D(1,11),D(1,11),"성인의 날"), ("JP",D(2,11),D(2,11),"건국기념일"),
    ("JP",D(2,23),D(2,23),"일왕 생일"), ("JP",D(3,21),D(3,21),"춘분날"), ("JP",D(3,22),D(3,22),"대체휴일"),
    ("JP",D(4,29),D(4,29),"쇼와의 날"), ("JP",D(5,3),D(5,3),"헌법기념일"), ("JP",D(5,4),D(5,4),"녹색의날"),
    ("JP",D(5,5),D(5,5),"어린이날"), ("JP",D(7,19),D(7,19),"바다의날"), ("JP",D(8,11),D(8,11),"산의날"),
    ("JP",D(9,20),D(9,20),"경로의날"), ("JP",D(9,23),D(9,23),"추분의날"), ("JP",D(10,11),D(10,11),"체육의날"),
    ("JP",D(11,3),D(11,3),"문화의날"), ("JP",D(11,23),D(11,23),"근로감사의날"),
    ("TW",D(1,1),D(1,1),"신정"), ("TW",D(2,4),D(2,10),"구정"), ("TW",D(2,28),D(3,1),"화평기념일"),
    ("TW",D(4,4),D(4,4),"어린이날"), ("TW",D(4,5),D(4,5),"청명절"), ("TW",D(4,6),D(4,6),"어린이날(대체)"),
    ("TW",D(4,30),D(5,1),"노동절"), ("TW",D(6,9),D(6,9),"단오절"), ("TW",D(9,15),D(9,15),"중추절(추석)"),
    ("TW",D(9,28),D(9,28),"스승의 날"), ("TW",D(10,10),D(10,11),"국경일(쌍십절)"),
    ("TW",D(10,25),D(10,25),"회수 기념일"), ("TW",D(12,24),D(12,25),"제헌절"), ("TW",D(12,31),D(12,31),"신정(대체)"),
    ("US",D(1,1),D(1,1),"신년"), ("US",D(1,18),D(1,18),"M.L.K 데이"), ("US",D(2,15),D(2,15),"프레지던트 데이"),
    ("US",D(5,31),D(5,31),"메모리얼 데이"), ("US",D(6,18),D(6,19),"노예해방기념일"),
    ("US",D(7,4),D(7,5),"독립 기념일"), ("US",D(9,6),D(9,6),"노동절"), ("US",D(10,11),D(10,11),"콜럼버스 데이"),
    ("US",D(11,11),D(11,11),"재향군인의날"), ("US",D(11,25),D(11,25),"추수감사절"), ("US",D(11,26),D(11,26),"B.F.D"),
    ("US",D(12,24),D(12,25),"성탄절"), ("US",D(12,31),D(12,31),"신년(대체)"),
    ("SG",D(1,1),D(1,1),"신정"), ("SG",D(2,6),D(2,8),"춘절"), ("SG",D(3,10),D(3,10),"하리 라야 뿌아사"),
    ("SG",D(3,26),D(3,26),"성금요일"), ("SG",D(5,1),D(5,1),"노동절"), ("SG",D(5,17),D(5,17),"하리 라야 하지"),
    ("SG",D(5,20),D(5,20),"석가탄신일"), ("SG",D(8,9),D(8,9),"국경절"), ("SG",D(10,28),D(10,28),"디 왈리"),
    ("SG",D(12,25),D(12,25),"성탄절"),
    ("ID",D(1,1),D(1,1),"신정"), ("ID",D(1,5),D(1,5),"이스라 미라즈"), ("ID",D(2,5),D(2,6),"구정"),
    ("ID",D(3,8),D(3,8),"힌두 새해"), ("ID",D(3,9),D(3,15),"르바란 연휴"), ("ID",D(3,25),D(3,26),"성금요일"),
    ("ID",D(3,28),D(3,28),"부활절"), ("ID",D(5,1),D(5,1),"노동절"), ("ID",D(5,6),D(5,6),"예수승천일"),
    ("ID",D(5,17),D(5,18),"희생제의 날"), ("ID",D(5,19),D(5,20),"석가탄신일"), ("ID",D(6,1),D(6,1),"빤짜실라의 날"),
    ("ID",D(6,6),D(6,6),"이슬람 신년"), ("ID",D(8,15),D(8,15),"무함마드 탄신일"), ("ID",D(8,17),D(8,17),"독립기념일"),
    ("ID",D(12,24),D(12,25),"성탄절"), ("ID",D(12,26),D(12,26),"이스라 미라즈"),
    ("PH",D(1,1),D(1,1),"신정"), ("PH",D(2,6),D(2,6),"구정"), ("PH",D(3,9),D(3,9),"이드 알피트르(미정)"),
    ("PH",D(3,25),D(3,27),"성주간"), ("PH",D(4,9),D(4,9),"용맹의 날"), ("PH",D(5,1),D(5,1),"노동절"),
    ("PH",D(5,16),D(5,16),"이드 알아드하(미정)"), ("PH",D(6,12),D(6,12),"독립기념일"), ("PH",D(8,21),D(8,21),"니노이 아퀴노"),
    ("PH",D(8,30),D(8,30),"영웅의 날"), ("PH",D(11,1),D(11,1),"만성절"), ("PH",D(11,2),D(11,2),"위령의 날"),
    ("PH",D(11,30),D(11,30),"보니파시오의 날"), ("PH",D(12,8),D(12,8),"성모마리아 축일"),
    ("PH",D(12,24),D(12,25),"성탄절"), ("PH",D(12,30),D(12,30),"리잘 기념일"), ("PH",D(12,31),D(12,31),"연말 공휴일"),
    ("", D(2,14),D(2,14),"발렌타인 데이"),
]
ORDER = ["CN","JP","TW","US","SG","ID","PH",""]
FILL = {"CN":3523306,"JP":14213626,"TW":7714047,"US":16768901,"SG":14152443,
        "ID":14999785,"PH":13428420,"":15923455}
RED, BLACK = 255, 0


def week_spans(week):
    """한 주(7일, 일~토) 안의 라벨 구간 목록: (국가, 이름, 시작열, 끝열) — 0부터."""
    spans = []
    for cc, s, e, name in H:
        cols = [i for i, d in enumerate(week) if s <= d <= e]
        if cols:
            spans.append((cc, name, cols[0], cols[-1]))
    spans.sort(key=lambda x: (ORDER.index(x[0]), x[2]))
    return spans


def assign_rows(spans):
    rows = []  # 각 줄의 사용 중인 열 집합
    out = []
    for sp in spans:
        need = set(range(sp[2], sp[3] + 1))
        for i, used in enumerate(rows):
            if not (used & need):
                used |= need; out.append((i, sp)); break
        else:
            rows.append(set(need)); out.append((len(rows) - 1, sp))
    return out, len(rows)


def build(path, save):
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False; xl.DisplayAlerts = False; xl.ScreenUpdating = False
    wb = xl.Workbooks.Open(os.path.abspath(path))
    try:
        tpl = wb.Worksheets("26")
        for s in wb.Worksheets:
            if s.Name == "27":
                s.Delete(); break
        ws = wb.Worksheets.Add()
        ws.Move(None, tpl)
        ws.Name = "27"
        ws.Cells.Font.Name = tpl.Range("A8").Font.Name
        for c in range(1, 9):
            ws.Columns(c).ColumnWidth = tpl.Columns(c).ColumnWidth

        def copy_row(src, dst):
            tpl.Rows(src).Copy(ws.Rows(dst))

        r = 1
        flags = []
        for m in range(1, 13):
            copy_row(1, r); copy_row(2, r + 1)
            ws.Cells(r, 1).Value = TITLE
            ws.Cells(r, 2).NumberFormat = "@"
            ws.Cells(r, 2).Value = f"{m:02d}月"
            r += 2
            first = dt.date(YEAR, m, 1)
            last = dt.date(YEAR, m, calendar.monthrange(YEAR, m)[1])
            start = first - dt.timedelta(days=(first.weekday() + 1) % 7)
            while start <= last:
                week = [start + dt.timedelta(days=i) for i in range(7)]
                in_month = [d if d.month == m else None for d in week]
                spans = week_spans([d if d else dt.date(1900, 1, 1) for d in in_month])
                placed, n_used = assign_rows(spans)
                n = max(3, n_used)
                copy_row(8, r)
                for k in range(1, n):
                    copy_row(9, r + k)
                copy_row(11, r + n)
                # 날짜 줄
                for i, d in enumerate(week):
                    c = ws.Cells(r, i + 1)
                    if d in KR:
                        c.NumberFormat = "@"
                        c.Value = f"{KR[d]} {d.day:02d}"
                        c.Font.Color = RED
                    else:
                        c.NumberFormat = "dd"
                        c.Value = (d - dt.date(1899, 12, 30)).days  # 엑셀 날짜 일련번호
                    c.Font.Bold = d.month == m
                # 공휴일 띠 + 국기
                for row_i, (cc, name, c1, c2) in placed:
                    rr = r + 1 + row_i
                    rng = ws.Range(ws.Cells(rr, c1 + 1), ws.Cells(rr, c2 + 1))
                    if c2 > c1:
                        rng.Merge()
                    rng.Interior.Color = FILL[cc]
                    cell = ws.Cells(rr, c1 + 1)
                    cell.NumberFormat = "@"
                    cell.Value = f"{cc} {name}" if cc else name
                    rng.Font.Size = 20; rng.Font.Bold = True; rng.Font.Color = BLACK
                    rng.VerticalAlignment = -4108; rng.WrapText = False
                    if c2 > c1 or not cc:
                        rng.HorizontalAlignment = -4108
                    else:  # 한 칸짜리: 국기 오른쪽에 글자, 넘치면 자동 축소
                        rng.HorizontalAlignment = -4131
                        rng.IndentLevel = 3
                        rng.ShrinkToFit = True
                    ws.Rows(rr).RowHeight = 31.5
                    if cc:
                        flags.append((cc, rr, c1 + 1))
                r += n + 1
                start += dt.timedelta(days=7)
            copy_row(24, r)
            r += 1
        # 행 복사로 따라온 '26' 시트 그림 지우고 국기 새로 넣기
        for i in range(ws.Shapes.Count, 0, -1):
            ws.Shapes(i).Delete()
        for cc, rr, col in flags:
            cell = ws.Cells(rr, col)
            pic = ws.Shapes.AddPicture(os.path.join(FLAG_DIR, f"{cc}.png"),
                                       False, True, cell.Left + 4, cell.Top, -1, -1)
            pic.LockAspectRatio = True
            pic.Height = 22
            if pic.Width > 36:
                pic.Width = 36
            pic.Left = cell.Left + 4
            pic.Top = cell.Top + (cell.RowHeight - pic.Height) / 2
            pic.Placement = 1  # 셀에 맞춰 이동·크기 조절
        ws.Cells.FormatConditions.Delete()
        ps, tps = ws.PageSetup, tpl.PageSetup
        ps.Orientation = tps.Orientation
        for a in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin", "HeaderMargin", "FooterMargin"):
            setattr(ps, a, getattr(tps, a))
        ps.CenterHorizontally = tps.CenterHorizontally
        ps.Zoom = False; ps.FitToPagesWide = 1; ps.FitToPagesTall = False
        ws.Activate(); ws.Range("A1").Select()
        try:
            tpl.Activate(); g = xl.ActiveWindow.DisplayGridlines; z = xl.ActiveWindow.Zoom
            ws.Activate(); xl.ActiveWindow.DisplayGridlines = g; xl.ActiveWindow.Zoom = z
            ws.Range("A1").Select()
        except Exception as e:
            print("창 설정 건너뜀:", e)
        print("마지막 행:", r - 1, "그림 수:", ws.Shapes.Count)
        if save:
            wb.Save()
            print("저장 완료")
    finally:
        xl.ScreenUpdating = True
        wb.Close(SaveChanges=False)
        xl.Quit()


if __name__ == "__main__":
    build(sys.argv[1], "--save" in sys.argv)
