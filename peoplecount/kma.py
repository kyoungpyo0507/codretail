"""기상청 날씨누리 '과거관측 - 일별자료' (서울 108)에서 일 최저·최고 기온을 가져온다. 인증키 필요 없음."""
import datetime as dt
import html
import math
import re
import urllib.request

URL = "https://www.weather.go.kr/w/weather/land/past-obs/obs-by-day.do?stn={stn}&yy={y}&mm={m}&obs=1"


def round_half_up(x):
    """엑셀 ROUND 와 같은 반올림 (6.5→7, -0.3→0, -2.5→-3)"""
    return int(math.copysign(math.floor(abs(x) + 0.5), x))


def month_temps(y, m, stn=108):
    """{date: (최저, 최고)} 실수. 관측값이 없는 날은 빠짐."""
    req = urllib.request.Request(URL.format(stn=stn, y=y, m=m), headers={"User-Agent": "Mozilla/5.0"})
    page = urllib.request.urlopen(req, timeout=30).read().decode("utf-8", "replace")
    head = re.search(r"cmp-table-topinfo.*?(\d{4})년\s*(\d{1,2})월", page, re.S)
    if not head or (int(head.group(1)), int(head.group(2))) != (y, m):
        raise RuntimeError(f"기상청 페이지가 {y}년 {m}월을 보여주지 않음")
    body = page[head.end():]
    body = body[:body.find("</table>")]
    txt = html.unescape(re.sub(r"<[^>]+>", " ", body)).replace("\xa0", " ")
    # 달력 표: 한 주마다 'N일' 줄이 먼저 나오고, 그다음 줄에 같은 순서로 날짜별 값 칸이 나옴
    out, pending = {}, []
    toks = list(re.finditer(r"(\d{1,2})일|평균기온:", txt))
    for i, t in enumerate(toks):
        if t.group(1):
            pending.append(int(t.group(1)))
            continue
        if not pending:
            continue
        day = pending.pop(0)
        end = toks[i + 1].start() if i + 1 < len(toks) else len(txt)
        block = txt[t.start():end]
        lo = re.search(r"최저기온:\s*(-?\d+(?:\.\d+)?)", block)
        hi = re.search(r"최고기온:\s*(-?\d+(?:\.\d+)?)", block)
        if lo and hi:
            out[dt.date(y, m, day)] = (float(lo.group(1)), float(hi.group(1)))
    return out


def daily(start, end, stn=108):
    """start~end 날짜별 (최저, 최고) 반올림 정수"""
    res, y, m = {}, start.year, start.month
    while (y, m) <= (end.year, end.month):
        for d, (lo, hi) in month_temps(y, m, stn).items():
            if start <= d <= end:
                res[d] = (round_half_up(lo), round_half_up(hi))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return res


if __name__ == "__main__":
    for d, v in daily(dt.date(2026, 11, 28), dt.date(2026, 12, 13)).items():
        print(d, v)
