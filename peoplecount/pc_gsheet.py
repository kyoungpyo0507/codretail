"""엑셀 PC1 시트 → 구글 시트 PC1 탭 (Apps Script 웹 앱 경유, google_apps_script.gs).

  py -3 pc_gsheet.py --info          # 연결·머리글·마지막 입력 날짜 확인
  py -3 pc_gsheet.py                 # 보낼 줄을 보여주기만
  py -3 pc_gsheet.py --send          # 실제로 보내기 (최근 40일, 같은 날짜는 덮어씀)

pc_config.json 의 "gsheet": {"url": "https://script.google.com/macros/s/.../exec", "secret": "..."}
"""
import argparse
import datetime as dt
import json
import sys
import urllib.request

import sunapi

HEADERS = ["1F", "2F", "2F유입", "1F OUT", "2F OUT", "1F 주말", "2F 주말"]   # 엑셀 PC1 B~H


def gs_config():
    g = sunapi.load_config().get("gsheet") or {}
    if not str(g.get("url", "")).startswith("https://script.google.com/"):
        raise RuntimeError("pc_config.json 의 gsheet.url 에 웹 앱 주소(https://script.google.com/…/exec)를 넣어주세요.")
    return g


def call(g, payload):
    payload = dict(payload, secret=g["secret"])
    req = urllib.request.Request(g["url"], data=json.dumps(payload).encode("utf-8"),
                                 headers={"Content-Type": "application/json; charset=utf-8"})
    raw = urllib.request.urlopen(req, timeout=300).read().decode("utf-8")
    try:
        res = json.loads(raw)
    except ValueError:
        raise RuntimeError("구글 시트 응답이 이상함 (웹 앱 배포의 액세스 권한이 '모든 사용자'인지 확인)")
    if not res.get("ok"):
        raise RuntimeError(f"구글 시트 오류: {res.get('error')}")
    return res


def excel_rows(wb, since):
    """엑셀 PC1에서 since 이후 값이 있는 줄 → 웹 앱에 보낼 형식"""
    import pc_daily
    ws = wb.Worksheets("PC1")
    last, vals = pc_daily.pc1_table(ws)
    rows = []
    for row in vals[1:]:
        text = row[0]
        if not text or row[1] in (None, ""):
            continue
        day = dt.datetime.strptime(str(text)[:8], "%y.%m.%d").date()
        if day < since:
            continue
        values = {}
        for h, v in zip(HEADERS, row[1:8]):
            if v in (None, ""):
                continue
            values[h] = round(v, 2) if h == "2F유입" else int(v)
        rows.append({"iso": day.isoformat(), "text": text, "values": values})
    return rows


def push(wb, log=print, days=40, send=True):
    g = gs_config()
    info = call(g, {"action": "info"})
    miss = [h for h in HEADERS if h.replace(" ", "") not in info["header"]]
    if miss:
        raise RuntimeError(f"구글 시트 '{info['tab']}' 1행에 없는 머리글: {miss} (있는 머리글: {info['header']})")
    if not info["lastFilled"]:
        raise RuntimeError("구글 시트에 입력된 날짜가 없어 어디서부터 보낼지 알 수 없음")
    gs_last = dt.date.fromisoformat(info["lastFilled"])
    rows = []
    # 쉬는 날이 길어도 빠지지 않게: 구글 시트 마지막 입력 다음 날부터는 기간 제한 없이 보냄
    since = min(dt.date.today() - dt.timedelta(days=days), gs_last + dt.timedelta(days=1))
    for r in excel_rows(wb, since):
        if dt.date.fromisoformat(r["iso"]) > gs_last:
            rows.append(r)                                   # 새 날짜: 전부
        else:                                                # 이미 있는 날짜: 주말 합계만
            wk = {h: v for h, v in r["values"].items() if h.endswith("주말")}
            if wk:
                rows.append(dict(r, values=wk))
    new = [r["text"] for r in rows if dt.date.fromisoformat(r["iso"]) > gs_last]
    wkd = [r["text"] for r in rows if dt.date.fromisoformat(r["iso"]) <= gs_last]
    log(f"구글 시트 '{info['tab']}': 마지막 입력 {gs_last} / 새 날짜 {len(new)}개 "
        f"{new[0] + ' ~ ' + new[-1] if new else ''} / 주말 합계만 {len(wkd)}개")
    if not rows or not send:
        return info
    res = call(g, {"action": "upsert", "rows": rows})
    log(f"구글 시트 반영: 기존 줄 {res['updated']}개 갱신, 새 줄 {res['added']}개 추가")
    return res


KR_WD = "월화수목금토일"


def push_temps(log=print, send=True, until=None):
    """기상청 서울 일 최저·최고(반올림) → 구글 시트 '기온' 탭. 이미 값이 있는 칸은 건드리지 않음."""
    import kma
    g = gs_config()
    info = call(g, {"action": "info", "tab": "TEMP"})
    if info.get("tab") != "기온":
        raise RuntimeError(f"앱스크립트가 '기온' 탭을 모름 (응답한 탭: {info.get('tab')}). 앱스크립트 새 버전 배포가 필요해요.")
    for h in ("최저", "최고"):
        if h not in info["header"]:
            raise RuntimeError(f"기온 탭 1행에 '{h}' 머리글이 없음 (있는 머리글: {info['header']})")
    if not info["lastFilled"]:
        raise RuntimeError("기온 탭에 입력된 날짜가 없어 어디서부터 채울지 알 수 없음")
    start = dt.date.fromisoformat(info["lastFilled"]) + dt.timedelta(days=1)
    end = until or dt.date.today() - dt.timedelta(days=1)
    if start > end:
        log(f"기온 탭: 이미 {start - dt.timedelta(days=1)}까지 있음")
        return {"updated": 0}
    temps = kma.daily(start, end)
    rows = [{"iso": d.isoformat(), "text": f"{d.year}년 {d.month}월 {d.day}일 {KR_WD[d.weekday()]}요일",
             "values": {"최저": lo, "최고": hi}} for d, (lo, hi) in sorted(temps.items())]
    gone = [d for d in (start + dt.timedelta(days=i) for i in range((end - start).days + 1)) if d not in temps]
    log(f"기온 탭: {start:%m/%d}~{end:%m/%d} 기상청 서울 값 {len(rows)}일"
        + "".join(f" · {d:%m/%d} {lo}/{hi}" for d, (lo, hi) in sorted(temps.items()))
        + (f" · 관측값 없음 {', '.join(f'{d:%m/%d}' for d in gone)}" if gone else ""))
    if not rows or not send:
        return {"updated": 0}
    res = call(g, {"action": "upsert", "tab": "TEMP", "onlyEmpty": True, "rows": rows})
    log(f"기온 탭 반영: {res['updated']}개 날짜 채움, 새 줄 {res['added']}개")
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--send", action="store_true")
    ap.add_argument("--info", action="store_true")
    a = ap.parse_args()
    if a.info:
        info = call(gs_config(), {"action": "info"})
        print("탭:", info["tab"], "/ 행 수:", info["lastRow"], "/ 마지막 입력:", info["lastFilled"])
        print("머리글:", info["header"])
        for r in info["tail"]:
            print("  ", r)
        return 0
    import pc_daily
    _, wb, _ = pc_daily.get_workbook()
    push(wb, send=a.send)
    push_temps(send=a.send)
    if not a.send:
        print("미리보기만 했어요. 실제로 보내려면 --send")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (RuntimeError, OSError) as e:
        print(f"중단: {e}")
        sys.exit(1)
