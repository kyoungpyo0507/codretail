"""한화 Wisenet 카메라(SUNAPI)에서 피플카운팅 시간대별 데이터를 받아온다."""
import json
import re
import time
import urllib.parse
import urllib.request
from pathlib import Path

CONFIG = Path(__file__).with_name("pc_config.json")


def load_config():
    return json.loads(CONFIG.read_text(encoding="utf-8"))


def parse_kv(text):
    out = {}
    for line in text.splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k.strip()] = v.strip()
    return out


class Camera:
    def __init__(self, host, user, password, timeout=20):
        self.base = f"http://{host}"
        mgr = urllib.request.HTTPPasswordMgrWithDefaultRealm()
        mgr.add_password(None, self.base, user, password)
        self.opener = urllib.request.build_opener(urllib.request.HTTPDigestAuthHandler(mgr))
        self.timeout = timeout

    def raw(self, cgi, msubmenu, action, **params):
        q = {"msubmenu": msubmenu, "action": action, **params}
        url = f"{self.base}/stw-cgi/{cgi}.cgi?" + urllib.parse.urlencode(q, safe=":,.-")
        with self.opener.open(url, timeout=self.timeout) as r:
            return r.read().decode("utf-8", "replace")

    def get(self, *a, **kw):
        return parse_kv(self.raw(*a, **kw))

    def search_day(self, day, channel=0):
        """day: 'YYYY-MM-DD'. 반환: {'in': [24개], 'out': [24개]} (0시~23시, 켜진 라인 합산)"""
        info = self.get("eventsources", "peoplecount", "view")
        p = f"Channel.{channel}."
        master = info[p + "MasterName"]
        lines = []
        for k, v in info.items():
            m = re.fullmatch(re.escape(p) + r"Line\.(\d+)\.Name", k)
            if m and v and info.get(f"{p}Line.{m.group(1)}.Enable") == "True":
                lines.append(v)
        opts = {f"Camera.{master}.Line.{name}.Direction": "In,Out" for name in lines}
        opts.update(Channel=channel, Mode="Start",
                    FromDate=f"{day}T00:00:00Z", ToDate=f"{day}T23:59:59Z")
        token = self.get("recording", "peoplecountsearch", "control", **opts)["SearchToken"]
        for _ in range(120):
            st = self.get("recording", "peoplecountsearch", "view", Type="Status", SearchToken=token)
            if st.get("Status") == "Completed":
                break
            time.sleep(0.5)
        else:
            raise TimeoutError("카메라 검색이 끝나지 않음")
        raw = self.raw("recording", "peoplecountsearch", "view", Type="Results", SearchToken=token)
        res = parse_kv(raw)
        out = {"in": [0] * 24, "out": [0] * 24}
        for k, v in res.items():
            m = re.search(r"Direction\.(In|Out)\.Result$", k, re.I) or \
                (re.search(r"\.Result$", k) and None)
            if not m:
                continue
            key = m.group(1).lower()
            vals = [int(x) for x in v.split(",") if x != ""][:24]
            for i, x in enumerate(vals):
                out[key][i] += x
        return out, raw
