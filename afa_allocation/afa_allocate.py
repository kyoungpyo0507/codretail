# -*- coding: utf-8 -*-
"""
27년 AFA 수주 → 매장별 1차 분배안 생성.

사용법 (프로젝트 폴더에서):
    python afa_allocation/afa_allocate.py

입력 (data_private/):
    25_26_판매_데이터_*.xlsx   시트 2025, 2026 (매장/날짜/품번/판매량/스타일/카테고리 ...)
    27SS 수주.xlsx            OAKLEY ORDER FORM 시트
    27FW 수주.xlsx            Sheet1
출력:
    data_private/27_AFA_매장분배안.xlsx

데이터는 data_private/ 에만 있고 이 스크립트에는 수치가 없습니다.
"""
import glob
import math
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding="utf-8")

# ------------------------------------------------------------------ 설정
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data_private")
OUT = os.path.join(DATA, "27_AFA_매장분배안.xlsx")

STORES = ["잠실", "부산", "영등포", "홍대", "수원", "제주", "용산"]
STORE_ALIAS = {"영등": "영등포"}
EXCLUDE_STORES = {"기장"}            # 폐점
STORE_OPEN = {"홍대": datetime(2025, 6, 19), "용산": datetime(2026, 5, 5)}

INITIAL_RATIO = 0.70        # 1차 분배 비율 (나머지는 보류 → 판매 반응 보고 추가 분배)
BULK_QTY = 10               # 한 매장·하루·한 품번 판매량이 이 이상이면 단체/특판으로 보고 제외
STYLE_MIN_QTY = 30          # 이월 품번 실적이 이 이상이면 품번 실적을 50% 반영
GROUP_MIN_QTY = 40          # 종류×용도 실적이 이 미만이면 종류 전체 비중 사용
SIZE_PRIOR = 30             # 사이즈 지수 보정 강도 (클수록 전체 평균에 가까움)

DATA_END = None             # 판매 데이터 마지막 날짜 (자동)

# 시즌별 참고 기간: (시작, 끝, 가중치)  끝은 자동으로 데이터 마지막 날짜까지 자름
PERIODS = {
    "SS": [(datetime(2025, 3, 1), datetime(2025, 8, 31), 0.3),
           (datetime(2026, 3, 1), datetime(2026, 8, 31), 0.7)],
    "FW": [(datetime(2025, 9, 1), datetime(2026, 2, 28), 0.3),
           (datetime(2026, 9, 1), datetime(2027, 2, 28), 0.7)],
}

# 판매 카테고리 코드 → 상품 종류(공통 묶음)
SALES_FAMILY = {
    "TS": "반팔티", "LS": "긴팔·맨투맨·후디", "KC": "긴팔·맨투맨·후디", "KP": "긴팔·맨투맨·후디",
    "JP": "아우터", "WB": "아우터", "VT": "아우터", "VS": "아우터",
    "PT": "긴바지", "ST": "반바지",
    "CP": "모자", "BN": "비니·넥워머", "NW": "비니·넥워머",
    "BP": "가방", "BB": "가방", "PO": "가방", "CB": "가방",
    "SO": "양말", "GL": "장갑", "HELMET": "헬멧", "신발": "신발",
    "ET": "기타", "BT": "기타", "UW": "기타",
}
# 수주 Material Group → 상품 종류
ORDER_FAMILY = {
    "T-SHIRT": "반팔티", "TANK TOP": "반팔티",
    "SWEATSHIRT": "긴팔·맨투맨·후디", "LONG SLEEVE": "긴팔·맨투맨·후디", "HOODIE": "긴팔·맨투맨·후디",
    "JACKET": "아우터", "TECH JACKET": "아우터", "VEST": "아우터",
    "PANT": "긴바지", "TECH PANT": "긴바지", "SHORT": "반바지",
    "HAT": "모자", "BEANIE": "비니·넥워머",
    "BACKPACK": "가방", "BAG": "가방",
    "SOCKS": "양말", "GLOVES": "장갑", "MITTEN": "장갑", "HELMET": "헬멧",
    "SNEAKER": "신발", "FLIP FLOP": "신발",
    "MISC": "기타",
}
# 사이즈 지수를 공유하는 묶음
SIZE_TYPE_OF_FAMILY = {
    "반팔티": "의류", "긴팔·맨투맨·후디": "의류", "아우터": "의류", "긴바지": "의류", "반바지": "의류",
    "신발": "신발",
}
LETTER = ["XS", "S", "M", "L", "XL", "XXL", "XXXL"]


def norm_store(s):
    s = STORE_ALIAS.get(s, s)
    return s


def norm_size(x):
    if x is None:
        return ""
    if isinstance(x, (int, float)):
        return f"{float(x):.1f}"
    s = str(x).strip().upper()
    try:
        return f"{float(s):.1f}"
    except ValueError:
        return s


def size_type(fam, size):
    t = SIZE_TYPE_OF_FAMILY.get(fam)
    if t == "의류" and size in LETTER:
        return "의류"
    if t == "신발" and re.fullmatch(r"\d+\.\d", size or ""):
        return "신발"
    return None


# ------------------------------------------------------------------ 판매 데이터
def load_sales():
    global DATA_END
    paths = sorted(glob.glob(os.path.join(DATA, "25_26_판매_데이터*.xlsx")))
    if not paths:
        sys.exit("판매 데이터 파일을 찾지 못했습니다: data_private/25_26_판매_데이터*.xlsx")
    wb = openpyxl.load_workbook(paths[-1], read_only=True, data_only=True)
    rows = []
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        hdr = [h for h in next(it)][:15]
        idx = {h: i for i, h in enumerate(hdr) if h}
        for r in it:
            if r[idx["품번"]] is None or r[idx["날짜"]] is None:
                continue
            rows.append({k: r[i] for k, i in idx.items()})
    wb.close()
    DATA_END = max(r["날짜"] for r in rows)
    return paths[-1], rows


def prep_sales(rows):
    """AFA 판매만, 비상품/대량판매 분리."""
    keep, bulk = [], []
    for r in rows:
        cat = r["카테고리"]
        if cat == "아이웨어" or cat not in SALES_FAMILY:
            continue
        code = str(r["품번"])
        if not re.match(r"^[A-Z0-9]+-", code):      # AS비용, 주문건 등
            continue
        st = norm_store(r["매장"])
        if st in EXCLUDE_STORES or st not in STORES:
            continue
        q = r["판매량"] or 0
        parts = code.split("-")
        rec = {
            "store": st, "date": r["날짜"], "code": code, "name": r["제품명"],
            "style": parts[0], "size": norm_size(parts[-1]) if len(parts) >= 3 else "",
            "family": SALES_FAMILY[cat], "vertical": str(r["스타일"] or "").upper(),
            "qty": q, "amount": r["순수매출"] or 0,
        }
        (bulk if q >= BULK_QTY else keep).append(rec)
    return keep, bulk


def open_days(store, start, end):
    s = max(start, STORE_OPEN.get(store, start))
    e = min(end, DATA_END)
    return max((e - s).days + 1, 0)


def store_rates(recs, season, key_fn):
    """key -> {store: 월평균 판매량(가중)}"""
    out = defaultdict(dict)
    per = PERIODS[season]
    qty = defaultdict(float)
    for r in recs:
        for pi, (a, b, w) in enumerate(per):
            if a <= r["date"] <= b:
                qty[(key_fn(r), pi, r["store"])] += r["qty"]
    keys = {k for k, _, _ in qty}
    for k in keys:
        for st in STORES:
            num = den = 0.0
            for pi, (a, b, w) in enumerate(per):
                d = open_days(st, a, b)
                if d < 30:
                    continue
                num += w * qty.get((k, pi, st), 0) / d * 30
                den += w
            out[k][st] = max(num / den, 0) if den else None
    # 실적 합계(가중 아님, 판단용)
    totals = defaultdict(float)
    for (k, _, _), v in qty.items():
        totals[k] += v
    return out, totals


def shares(rate):
    vals = {s: v for s, v in rate.items() if v is not None}
    t = sum(vals.values())
    if t <= 0:
        return None
    return {s: vals.get(s, 0) / t for s in STORES}


def size_index(recs):
    cnt = defaultdict(Counter)
    for r in recs:
        t = size_type(r["family"], r["size"])
        if t and r["qty"] > 0:
            cnt[(t, r["store"])][r["size"]] += r["qty"]
            cnt[(t, "전체")][r["size"]] += r["qty"]
    idx = {}
    for t in ("의류", "신발"):
        tot = cnt[(t, "전체")]
        N = sum(tot.values()) or 1
        P = {sz: n / N for sz, n in tot.items()}
        for st in STORES:
            c = cnt[(t, st)]
            Ns = sum(c.values())
            for sz, p in P.items():
                ps = (c.get(sz, 0) + SIZE_PRIOR * p) / (Ns + SIZE_PRIOR)
                idx[(t, st, sz)] = ps / p if p > 0 else 1.0
    return idx, cnt


# ------------------------------------------------------------------ 수주
def load_order(path, season):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    hdr, rows, empty = None, [], 0
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            if r and r[0] == "Season":
                hdr = [str(h).replace("\n", " ").strip() if h is not None else f"c{i}" for i, h in enumerate(r)]
            continue
        if r[0] is None:
            empty += 1
            if empty > 200:
                break
            continue
        empty = 0
        d = dict(zip(hdr, r))
        q = next((d[h] for h in hdr if h.startswith("Order Qty")), None)
        if not isinstance(q, (int, float)) or q <= 0:
            continue
        retail = d.get("Retail price (VAT Inclu.)") or d.get("*Retail price") or 0
        if season == "SS":
            style = str(d.get("Base Material") or d.get("Material"))
        else:
            style = str(d.get("Material")).split("-")[0]
        grp = str(d.get("Material Group Desc.") or "").upper()
        rows.append({
            "season": season, "avd": d.get("AVD date"), "sku": d.get("SKU"),
            "style": style, "desc": d.get("Material Description"),
            "color": d.get("Color Code"), "color_text": d.get("Color Text"),
            "size": norm_size(d.get("Dimension Size")), "group": grp,
            "vertical": str(d.get("Vertical") or "").upper(), "biz": d.get("Business cat"),
            "lifecycle": d.get("Lifecycle SKU"), "retail": retail, "qty": int(q),
            "family": ORDER_FAMILY.get(grp, "기타"),
        })
    wb.close()
    return rows


# ------------------------------------------------------------------ 분배
def largest_remainder(total, weights):
    s = sum(weights.values())
    if total <= 0 or s <= 0:
        return {k: 0 for k in weights}
    raw = {k: total * w / s for k, w in weights.items()}
    base = {k: math.floor(v) for k, v in raw.items()}
    left = total - sum(base.values())
    for k in sorted(raw, key=lambda k: (raw[k] - base[k], weights[k]), reverse=True)[:left]:
        base[k] += 1
    return base


def allocate(orders, season, recs):
    fv_rate, fv_tot = store_rates(recs, season, lambda r: (r["family"], r["vertical"]))
    f_rate, f_tot = store_rates(recs, season, lambda r: r["family"])
    a_rate, _ = store_rates(recs, season, lambda r: "전체")
    st_rate, st_tot = store_rates(recs, season, lambda r: r["style"])
    all_share = shares(a_rate["전체"])
    sidx, _ = size_index(recs)

    out = []
    for o in orders:
        basis = None
        sh = None
        k = (o["family"], o["vertical"])
        if fv_tot.get(k, 0) >= GROUP_MIN_QTY and shares(fv_rate[k]):
            sh, basis = shares(fv_rate[k]), f"{o['family']}·{o['vertical']}"
        elif f_tot.get(o["family"], 0) >= GROUP_MIN_QTY and shares(f_rate[o["family"]]):
            sh, basis = shares(f_rate[o["family"]]), f"{o['family']}(용도 전체)"
        else:
            sh, basis = all_share, "AFA 전체"
        if st_tot.get(o["style"], 0) >= STYLE_MIN_QTY and shares(st_rate[o["style"]]):
            ss = shares(st_rate[o["style"]])
            sh = {s: 0.5 * sh[s] + 0.5 * ss[s] for s in STORES}
            basis += " + 이월품번 실적"
        t = size_type(o["family"], o["size"])
        w = {s: sh[s] * (sidx.get((t, s, o["size"]), 1.0) if t else 1.0) for s in STORES}
        first = round(o["qty"] * INITIAL_RATIO)
        alloc = largest_remainder(first, w)
        out.append({**o, "alloc": alloc, "basis": basis, "share": sh})
    return out, {"fv": (fv_rate, fv_tot), "f": (f_rate, f_tot), "all": all_share}


# ------------------------------------------------------------------ 엑셀
HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(color="FFFFFF", bold=True)
STORE_FILL = PatternFill("solid", fgColor="FFF2CC")
RES_FILL = PatternFill("solid", fgColor="E2EFDA")
TOT_FONT = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.font = HDR_FILL, HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_alloc_sheet(wb, title, rows):
    ws = wb.create_sheet(title)
    cols = ["입고예정", "구분", "Lifecycle", "SKU", "품번(스타일)", "상품명", "컬러", "컬러명", "사이즈",
            "Material Group", "용도", "종류(분석묶음)", "소비자가", "수주수량"] + STORES + ["1차 합계", "보류(추가분배용)", "분배 근거"]
    ws.append(cols)
    style_header(ws, 1, len(cols))
    s0 = cols.index(STORES[0]) + 1
    s1 = s0 + len(STORES) - 1
    qcol = cols.index("수주수량") + 1
    rows = sorted(rows, key=lambda r: (str(r["avd"]), r["family"], str(r["style"]), str(r["color"]), LETTER.index(r["size"]) if r["size"] in LETTER else 99, r["size"]))
    for i, r in enumerate(rows, start=2):
        ws.append([
            r["avd"].date() if hasattr(r["avd"], "date") else r["avd"], r["biz"], r["lifecycle"], r["sku"], r["style"], r["desc"],
            r["color"], r["color_text"], r["size"], r["group"], r["vertical"], r["family"], r["retail"], r["qty"],
            *[r["alloc"][s] for s in STORES], None, None, r["basis"],
        ])
        L0, L1, Q = get_column_letter(s0), get_column_letter(s1), get_column_letter(qcol)
        ws.cell(row=i, column=s1 + 1, value=f"=SUM({L0}{i}:{L1}{i})")
        ws.cell(row=i, column=s1 + 2, value=f"={Q}{i}-{get_column_letter(s1 + 1)}{i}")
        for c in range(s0, s1 + 1):
            ws.cell(row=i, column=c).fill = STORE_FILL
        ws.cell(row=i, column=s1 + 2).fill = RES_FILL
    last = len(rows) + 1
    tr = last + 1
    ws.cell(row=tr, column=1, value="합계").font = TOT_FONT
    for c in [qcol] + list(range(s0, s1 + 3)):
        L = get_column_letter(c)
        cell = ws.cell(row=tr, column=c, value=f"=SUM({L}2:{L}{last})")
        cell.font = TOT_FONT
    # 금액 합계 (소비자가 × 수량)
    pr = get_column_letter(cols.index("소비자가") + 1)
    ar = tr + 1
    ws.cell(row=ar, column=1, value="소비자가 금액").font = TOT_FONT
    for c in [qcol] + list(range(s0, s1 + 3)):
        L = get_column_letter(c)
        ws.cell(row=ar, column=c, value=f"=SUMPRODUCT(${pr}$2:${pr}${last},{L}2:{L}{last})").number_format = "#,##0"
    ws.freeze_panes = ws.cell(row=2, column=s0)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last}"
    widths = {"상품명": 26, "컬러명": 18, "분배 근거": 30, "SKU": 16, "Material Group": 13, "종류(분석묶음)": 14}
    for c, name in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(c)].width = widths.get(name, 9 if name in STORES else 11)
    ws.row_dimensions[1].height = 32
    ws.cell(row=1, column=cols.index("소비자가") + 1).number_format = "#,##0"
    for i in range(2, last + 1):
        ws.cell(row=i, column=cols.index("소비자가") + 1).number_format = "#,##0"
        ws.cell(row=i, column=1).number_format = "yyyy-mm-dd"
    return ws


def write_share_sheet(wb, info_by_season):
    ws = wb.create_sheet("매장비중")
    r = 1
    for season, info in info_by_season.items():
        fv_rate, fv_tot = info["fv"]
        ws.cell(row=r, column=1, value=f"27{season} 참고: 종류×용도별 매장 비중 (월평균 판매 기준, 대량판매 제외)").font = Font(bold=True, size=12)
        r += 1
        hdr = ["종류", "용도", "실적수량"] + STORES
        for c, h in enumerate(hdr, start=1):
            ws.cell(row=r, column=c, value=h)
        style_header(ws, r, len(hdr))
        r += 1
        ws.cell(row=r, column=1, value="AFA 전체")
        for c, s in enumerate(STORES, start=4):
            ws.cell(row=r, column=c, value=info["all"][s]).number_format = "0.0%"
        r += 1
        for k in sorted(fv_tot, key=lambda k: (k[0], -fv_tot[k])):
            sh = shares(fv_rate[k])
            if not sh or fv_tot[k] < 10:
                continue
            ws.cell(row=r, column=1, value=k[0])
            ws.cell(row=r, column=2, value=k[1])
            ws.cell(row=r, column=3, value=fv_tot[k])
            for c, s in enumerate(STORES, start=4):
                ws.cell(row=r, column=c, value=sh[s]).number_format = "0.0%"
            r += 1
        r += 2
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 12
    return ws


def write_size_sheet(wb, recs):
    ws = wb.create_sheet("사이즈지수")
    idx, cnt = size_index(recs)
    r = 1
    ws.cell(row=r, column=1, value="매장별 사이즈 지수 (1.00=전체 평균, 1보다 크면 그 매장에서 그 사이즈가 더 잘 팔림)").font = Font(bold=True, size=12)
    r += 2
    for t in ("의류", "신발"):
        sizes = [s for s in (LETTER if t == "의류" else sorted(cnt[(t, "전체")], key=float)) if s in cnt[(t, "전체")]]
        hdr = [t] + sizes
        for c, h in enumerate(hdr, start=1):
            ws.cell(row=r, column=c, value=h)
        style_header(ws, r, len(hdr))
        r += 1
        tot = cnt[(t, "전체")]
        N = sum(tot.values())
        ws.cell(row=r, column=1, value="전체 판매비중")
        for c, sz in enumerate(sizes, start=2):
            ws.cell(row=r, column=c, value=tot[sz] / N).number_format = "0.0%"
        r += 1
        for st in STORES:
            ws.cell(row=r, column=1, value=st)
            for c, sz in enumerate(sizes, start=2):
                ws.cell(row=r, column=c, value=round(idx.get((t, st, sz), 1.0), 2)).number_format = "0.00"
            r += 1
        r += 2
    ws.column_dimensions["A"].width = 14
    return ws


def write_bulk_sheet(wb, bulk):
    ws = wb.create_sheet("대량판매(제외)")
    hdr = ["매장", "날짜", "품번", "상품명", "판매량", "순수매출"]
    ws.append(hdr)
    style_header(ws, 1, len(hdr))
    for b in sorted(bulk, key=lambda b: (b["store"], b["date"])):
        ws.append([b["store"], b["date"].date(), b["code"], b["name"], b["qty"], b["amount"]])
    for i in range(2, len(bulk) + 2):
        ws.cell(row=i, column=2).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=6).number_format = "#,##0"
    for c, w in zip("ABCDEF", (8, 12, 20, 30, 8, 14)):
        ws.column_dimensions[c].width = w
    return ws


def write_summary(wb, sales_file, n_keep, bulk, result):
    ws = wb.active
    ws.title = "요약"
    ws["A1"] = "27년 AFA 매장 분배안 (1차)"
    ws["A1"].font = Font(bold=True, size=14)
    lines = [
        ("판매 데이터", f"{os.path.basename(sales_file)} (마지막 판매일 {DATA_END:%Y-%m-%d})"),
        ("1차 분배 비율", f"수주수량의 {INITIAL_RATIO:.0%} — 나머지는 '보류'로 남겨 입고 2~4주 판매를 보고 추가 분배"),
        ("매장 비중 기준", "시즌 판매기간의 매장별 월평균 판매량 (SS=3~8월, FW=9~2월 / 26년 70%, 25년 30%)"),
        ("묶음", "27년 상품은 대부분 신상품이라 '종류×용도'(예: 반팔티·LIFESTYLE)로 26년 실적과 연결. 실적이 적으면 종류 전체 → AFA 전체 순으로 사용"),
        ("이월 상품", f"같은 품번의 25·26년 판매가 {STYLE_MIN_QTY}개 이상이면 품번 실적을 50% 반영"),
        ("사이즈", "의류·신발은 매장별 사이즈 판매 비중(사이즈지수 시트)을 곱해 사이즈별 수량을 조정"),
        ("제외", f"아이웨어, AS비용·주문건, 기장점(폐점), 한 매장·하루·한 품번 {BULK_QTY}개 이상 대량판매 {len(bulk)}건 (대량판매(제외) 시트)"),
        ("영업기간 보정", "홍대(25.6.19 오픈)·용산(26.5.5 오픈)은 영업한 기간만으로 월평균을 계산"),
        ("수정 방법", "분배 시트의 노란 칸(매장 수량)을 고치면 1차 합계·보류·합계가 자동 계산됩니다"),
    ]
    r = 3
    for k, v in lines:
        ws.cell(row=r, column=1, value=k).font = Font(bold=True)
        ws.cell(row=r, column=2, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value="매장별 1차 분배 수량 / 소비자가 금액").font = Font(bold=True, size=12)
    r += 1
    hdr = ["시즌", "구분"] + STORES + ["1차 합계", "보류", "수주 합계"]
    for c, h in enumerate(hdr, start=1):
        ws.cell(row=r, column=c, value=h)
    style_header(ws, r, len(hdr))
    r += 1
    for season, rows in result.items():
        for label, fn in (("수량", lambda x, s: x["alloc"][s]), ("금액", lambda x, s: x["alloc"][s] * (x["retail"] or 0))):
            ws.cell(row=r, column=1, value=f"27{season}")
            ws.cell(row=r, column=2, value=label)
            tot = 0
            for c, s in enumerate(STORES, start=3):
                v = sum(fn(x, s) for x in rows)
                tot += v
                ws.cell(row=r, column=c, value=v).number_format = "#,##0"
            allq = sum(x["qty"] * (1 if label == "수량" else (x["retail"] or 0)) for x in rows)
            ws.cell(row=r, column=3 + len(STORES), value=tot).number_format = "#,##0"
            ws.cell(row=r, column=4 + len(STORES), value=allq - tot).number_format = "#,##0"
            ws.cell(row=r, column=5 + len(STORES), value=allq).number_format = "#,##0"
            r += 1
    r += 1
    ws.cell(row=r, column=1, value="※ 요약 표는 생성 시점 값입니다. 분배 시트에서 수량을 고치면 각 시트 맨 아래 합계를 보세요.").font = Font(italic=True, color="808080")
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 14
    for c in range(3, 3 + len(STORES) + 3):
        ws.column_dimensions[get_column_letter(c)].width = 14
    return ws


def main():
    sales_file, raw = load_sales()
    keep, bulk = prep_sales(raw)
    print(f"판매 데이터: {os.path.basename(sales_file)}  마지막 {DATA_END:%Y-%m-%d}  AFA {len(keep)}행  대량판매 제외 {len(bulk)}건")
    result, info = {}, {}
    for season, fname in (("SS", "27SS 수주.xlsx"), ("FW", "27FW 수주.xlsx")):
        p = os.path.join(DATA, fname)
        if not os.path.exists(p):
            print("없음:", fname)
            continue
        orders = load_order(p, season)
        rows, inf = allocate(orders, season, keep)
        result[season], info[season] = rows, inf
        q = sum(o["qty"] for o in orders)
        a = sum(sum(r["alloc"].values()) for r in rows)
        print(f"27{season}: {len(orders)} SKU, 수주 {q}개 → 1차 {a}개, 보류 {q - a}개")
        print("   매장별:", {s: sum(r["alloc"][s] for r in rows) for s in STORES})
    wb = openpyxl.Workbook()
    write_summary(wb, sales_file, len(keep), bulk, result)
    for season, rows in result.items():
        write_alloc_sheet(wb, f"27{season} 분배", rows)
    write_share_sheet(wb, info)
    write_size_sheet(wb, keep)
    write_bulk_sheet(wb, bulk)
    wb.save(OUT)
    print("저장:", OUT)


if __name__ == "__main__":
    main()
