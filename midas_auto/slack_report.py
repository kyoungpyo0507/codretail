"""
'0.2026 전매장 보고용.xlsx' 2026 시트에서 하루치 매장별 매출 + 매장별 TOP3 보고문을 만들고
슬랙 '나와의 대화'(또는 지정 채널)로 보냄.

사용 예:
  python slack_report.py                  # 어제 날짜 미리보기만 (보내지 않음)
  python slack_report.py --date 20261208  # 특정 날짜 미리보기
  python slack_report.py --send           # 슬랙으로 보내기 (slack_config.json 필요)

slack_config.json (이 폴더에 직접 만들기, 절대 공유·커밋 금지):
  {"token": "xoxp-...", "channel": "U0123456789"}
  - token  : 슬랙 앱의 User OAuth Token (권한: chat:write)
  - channel: 내 멤버 ID (U로 시작) → '나와의 대화'로 감
"""
import argparse
import datetime as dt
import json
import os
import shutil
import sys
import tempfile
import urllib.request

import openpyxl

from oakley_sales_flow import BASE_DIR, log

REPORT_PATH = os.path.join(BASE_DIR, "0.2026 전매장 보고용.xlsx")
CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "slack_config.json")
# (데이터의 매장 이름, 보고서 표시 이름, 매장 폴더) — 순서대로 표시
STORES = [("잠실", "잠실", "1.잠실"), ("부산", "부산", "2.부산"), ("영등", "영등포", "3.영등포"),
          ("홍대", "홍대", "4.홍대"), ("수원", "수원", "5.수원"), ("제주", "제주", "6.제주"),
          ("용산", "용산", "7.용산")]
EXCLUDE_TOP = {"AS비용"}  # TOP3에서 뺄 제품명
EYEWEAR = "아이웨어"      # '카테고리' 열 값 — 아이웨어 / AFA(어패럴·풋웨어·액세서리, 그 외 전부)로 TOP3를 나눔
WEEKDAY = "월화수목금토일"


COLS = ("매장", "날짜", "제품명", "카테고리", "판매량", "매출금액")


def read_sheets(path, wants):
    """wants = {시트이름: keep(날짜)} → {시트이름: (행 목록, 그 시트에 한 번이라도 나온 매장 집합)}.
    엑셀에 열려 있으면 직접 못 읽으므로 임시 복사본을 한 번만 만들어 읽음 (copy2는 열린 파일도 복사됨)"""
    tmp = os.path.join(tempfile.gettempdir(), "oakley_report_copy.xlsx")
    shutil.copy2(path, tmp)
    wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
    out = {}
    try:
        for sheet, keep in wants.items():
            if sheet not in wb.sheetnames:
                raise RuntimeError(f"보고용 파일에 '{sheet}' 시트가 없습니다")
            it = wb[sheet].iter_rows(values_only=True)
            hdr = list(next(it))
            col = {name: hdr.index(name) for name in COLS}
            rows, stores = [], set()
            for r in it:
                d = r[col["날짜"]]
                if not hasattr(d, "date"):
                    continue
                stores.add(r[col["매장"]])
                if keep(d.date()):
                    row = {k: r[i] for k, i in col.items()}
                    row["날짜"] = d.date()
                    rows.append(row)
            out[sheet] = (rows, stores)
        return out
    finally:
        wb.close()
        os.remove(tmp)


def total(rs, cond=lambda r: True):
    return (sum(r["판매량"] or 0 for r in rs if cond(r)), sum(r["매출금액"] or 0 for r in rs if cond(r)))


def pct(cur, prev):
    if prev is None:
        return "신규"
    if prev <= 0:
        return "-"
    return f"{(cur / prev - 1) * 100:+.0f}%"


def width(s):
    return sum(2 if ord(c) > 0x2E80 else 1 for c in s)


def pad(s, n, right=False):
    sp = " " * max(0, n - width(s))
    return sp + s if right else s + sp


def won(v):
    return f"{int(round(v)):,}"


def top3(rs):
    """제품별로 합친 뒤 판매량 → 매출금액 순 TOP3 (반품으로 0 이하가 된 제품, AS비용 제외)"""
    agg = {}
    for r in rs:
        nm = str(r["제품명"])
        if nm in EXCLUDE_TOP:
            continue
        s = agg.setdefault(nm, [0, 0])
        s[0] += r["판매량"] or 0
        s[1] += r["매출금액"] or 0
    top = sorted(((k, v) for k, v in agg.items() if v[0] > 0), key=lambda kv: (-kv[1][0], -kv[1][1]))[:3]
    if not top:
        return "판매 없음"
    return "\n".join(f"{i}. {short(k)}  {int(v[0])}개 {man(v[1])}" for i, (k, v) in enumerate(top, 1))


def short(name, n=20):
    name = " ".join(name.split())
    return name if len(name) <= n else name[:n].rstrip() + "…"


def man(v):
    """580800 → '58.1만', 67200 → '6.7만' (휴대폰에서 한 줄에 들어가게)"""
    return f"{v / 10000:,.1f}만"


def build(day):
    m1 = day.replace(day=1)
    ly_day = day - dt.timedelta(days=364)                    # 작년 같은 요일 (52주 전)
    ly_m1, ly_end = m1.replace(year=m1.year - 1), day.replace(year=day.year - 1)  # 작년 같은 기간(1일~같은 날짜)
    lo, hi = min(ly_day, ly_m1), max(ly_day, ly_end)
    data = read_sheets(REPORT_PATH, {str(day.year): lambda x: m1 <= x <= day,
                                     str(day.year - 1): lambda x: lo <= x <= hi})
    month = data[str(day.year)][0]
    ly_all, ly_stores = data[str(day.year - 1)]
    rows = [r for r in month if r["날짜"] == day]
    title = f"*[오클리] {day:%m/%d}({WEEKDAY[day.weekday()]}) 매장별 매출*"
    if not rows:
        return title + "\n데이터가 없습니다. (다운로드·이어 붙이기가 끝났는지 확인하세요)"

    lines = [pad("매장", 6) + pad("수량", 5, True) + pad("매출", 9, True) + pad("전년", 7, True) + pad("월누적", 8, True)]
    tops = []
    T = {"q": 0, "a": 0, "ly": 0, "mtd": 0, "lymtd": 0}
    for key, name, folder in STORES:
        rs = [r for r in rows if r["매장"] == key]
        q, a = total(rs)
        mtd = total(month, lambda r: r["매장"] == key)[1]
        # 작년 시트에 이 매장이 아예 없으면 신규 매장
        ly = [r for r in ly_all if r["매장"] == key] if key in ly_stores else None
        if ly is None:
            ly_a = ly_mtd = None
        else:
            ly_a = total(ly, lambda r: r["날짜"] == ly_day)[1]
            ly_mtd = total(ly, lambda r: ly_m1 <= r["날짜"] <= ly_end)[1]
        T["q"] += q; T["a"] += a
        if ly is not None:  # 합계 전년비는 작년에도 있던 매장끼리만 (신규 매장 제외)
            T["a_c"] = T.get("a_c", 0) + a; T["mtd"] += mtd
            T["ly"] += ly_a; T["lymtd"] += ly_mtd
        lines.append(pad(name, 6) + pad(f"{int(q)}", 5, True) + pad(man(a), 9, True)
                     + pad(pct(a, ly_a), 7, True) + pad(pct(mtd, ly_mtd), 8, True))
        eye = [r for r in rs if r["카테고리"] == EYEWEAR]
        etc = [r for r in rs if r["카테고리"] != EYEWEAR]
        tops.append(f"*{name}*  {int(q)}개 · {man(a)}\n"
                    f"_아이웨어_\n{top3(eye)}\n_AFA_\n{top3(etc)}")
    lines.append("─" * 35)
    lines.append(pad("합계", 6) + pad(f"{int(T['q'])}", 5, True) + pad(man(T["a"]), 9, True)
                 + pad(pct(T.get("a_c", 0), T["ly"]), 7, True) + pad(pct(T["mtd"], T["lymtd"]), 8, True))
    note = (f"_전년: {ly_day:%y/%m/%d}({WEEKDAY[ly_day.weekday()]}) 같은 요일 · "
            f"월누적: {m1:%m/%d}~{day:%m/%d} vs 전년 같은 기간 · 합계 전년비는 신규 매장 제외_")
    return (f"{title}\n```\n" + "\n".join(lines) + "\n```\n" + note + "\n\n"
            f"*매장별 TOP3*\n\n" + "\n\n".join(tops))


def send(text):
    if not os.path.exists(CONFIG_PATH):
        raise RuntimeError(f"슬랙 설정 파일이 없습니다: {CONFIG_PATH}")
    cfg = json.load(open(CONFIG_PATH, encoding="utf-8-sig"))
    token = cfg.get("token", "").strip()
    if not token.startswith("xox"):
        raise RuntimeError("slack_config.json 의 token 칸에 xoxp- 로 시작하는 토큰을 넣어주세요.")
    channel = cfg.get("channel", "").strip()
    if not channel.startswith(("U", "C", "D", "G")):
        # 멤버 ID를 안 넣었으면 토큰 주인(나)의 ID를 슬랙에서 받아옴 → '나와의 대화'
        me = slack_api(token, "auth.test", {})
        channel = me["user_id"]
    slack_api(token, "chat.postMessage", {"channel": channel, "text": text})
    log("슬랙 보고 전송 완료")


def slack_api(token, method, payload):
    req = urllib.request.Request(
        f"https://slack.com/api/{method}",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json; charset=utf-8",
                 "Authorization": f"Bearer {token}"})
    res = json.load(urllib.request.urlopen(req, timeout=30))
    if not res.get("ok"):
        raise RuntimeError(f"슬랙 {method} 실패: {res.get('error')}")
    return res


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--date", default="", help="YYYYMMDD (기본: 어제)")
    p.add_argument("--send", action="store_true", help="슬랙으로 보내기 (없으면 미리보기만)")
    a = p.parse_args()
    if "-" in a.date:  # 기간(20261201-20261207)이면 마지막 날짜로 보고
        a.date = a.date.split("-")[-1]
    day = (dt.datetime.strptime(a.date.strip(), "%Y%m%d").date() if a.date.strip()
           else dt.date.today() - dt.timedelta(days=1))
    text = build(day)
    print(text)
    if a.send:
        send(text)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (RuntimeError, ValueError) as e:
        log(f"중단: {e}")
        sys.exit(1)
