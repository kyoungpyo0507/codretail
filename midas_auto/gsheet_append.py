"""
'0.2026 전매장 보고용.xlsx' 2026 시트에서 구글 시트의 마지막 날짜 이후 행을 골라
구글 스프레드시트 맨 아래에 이어 붙임 (Apps Script 웹 앱 경유, google_apps_script.gs).

  python gsheet_append.py           # 붙일 행을 보여주기만 (보내지 않음)
  python gsheet_append.py --send    # 실제로 붙이기
  python gsheet_append.py --info    # 구글 시트 연결·머리글·마지막 날짜 확인

gsheet_config.json (공유·커밋 금지): {"url": "https://script.google.com/macros/s/.../exec", "secret": "..."}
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

from oakley_sales_flow import log
from slack_report import REPORT_PATH

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "gsheet_config.json")
NCOL = 15


def call(cfg, payload):
    payload = dict(payload, secret=cfg["secret"])
    req = urllib.request.Request(cfg["url"], data=json.dumps(payload).encode("utf-8"),
                                 headers={"Content-Type": "application/json; charset=utf-8"})
    raw = urllib.request.urlopen(req, timeout=300).read().decode("utf-8")
    try:
        res = json.loads(raw)
    except ValueError:
        raise RuntimeError("구글 시트 응답이 이상함 (웹 앱 배포의 액세스 권한이 '모든 사용자'인지 확인)")
    if not res.get("ok"):
        raise RuntimeError(f"구글 시트 오류: {res.get('error')}")
    return res


def load_config():
    if not os.path.exists(CONFIG_PATH):
        raise RuntimeError(f"설정 파일이 없습니다: {CONFIG_PATH}")
    cfg = json.load(open(CONFIG_PATH, encoding="utf-8-sig"))
    if not str(cfg.get("url", "")).startswith("https://script.google.com/"):
        raise RuntimeError("gsheet_config.json 의 url 칸에 웹 앱 주소(https://script.google.com/…/exec)를 넣어주세요.")
    return cfg


def plain(v):
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d")
    return v


def report_rows_after(last):
    """보고용 2026 시트에서 날짜가 last 이후인 행 (머리글 이름 → 값)"""
    tmp = os.path.join(tempfile.gettempdir(), "oakley_gsheet_copy.xlsx")
    shutil.copy2(REPORT_PATH, tmp)  # 엑셀에 열려 있어도 복사됨
    wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
    try:
        it = wb["2026"].iter_rows(values_only=True)
        hdr = [str(h).strip() for h in next(it)[:NCOL]]
        rows = []
        for r in it:
            d = r[1]
            if hasattr(d, "date") and d.date() > last:
                rows.append({h: plain(v) for h, v in zip(hdr, r[:NCOL])})
        return hdr, rows
    finally:
        wb.close()
        os.remove(tmp)


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--send", action="store_true")
    p.add_argument("--info", action="store_true")
    a = p.parse_args()
    cfg = load_config()
    info = call(cfg, {"action": "info"})
    log(f"구글 시트 '{info['tab']}': {info['lastRow']}행, 마지막 날짜 {info['maxDate'] or '없음'}")
    if a.info:
        print("머리글:", info["header"])
        return 0
    if not info["maxDate"]:
        raise RuntimeError("구글 시트에 기존 날짜가 없어 어디서부터 붙일지 알 수 없습니다.")
    last = dt.date.fromisoformat(info["maxDate"])
    hdr, rows = report_rows_after(last)
    miss = [h for h in hdr if h not in info["header"]]
    if miss:
        raise RuntimeError(f"구글 시트 1행에 없는 머리글: {miss}")
    if not rows:
        log(f"구글 시트: {last} 이후 새 데이터 없음")
        return 0
    days = sorted({r["날짜"] for r in rows})
    log(f"구글 시트에 붙일 행: {len(rows)}행 (날짜 {', '.join(days)})")
    if not a.send:
        log("미리보기만 했습니다. 실제로 붙이려면 --send")
        return 0
    res = call(cfg, {"action": "append", "rows": rows})
    if res["added"]:
        log(f"구글 시트 붙임: {res['from']}~{res['to']}행 ({res['added']}행)")
    else:
        log("구글 시트: 이미 같은 매장·날짜 데이터가 있어 건너뜀")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (RuntimeError, ValueError, OSError) as e:
        log(f"중단: {e}")
        sys.exit(1)
