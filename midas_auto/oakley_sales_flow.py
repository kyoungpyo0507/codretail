"""
Midas7Head '상품별 매출흐름' (사입처: 오클리) 매장별·일자별 엑셀 자동 저장

사용 예:
  python oakley_sales_flow.py                      # 어제 하루, 7개 매장 전체
  python oakley_sales_flow.py --date 20261208      # 특정 하루
  python oakley_sales_flow.py --date 20261201 --to 20261207
  python oakley_sales_flow.py --stores 잠실,부산 --overwrite

준비: Midas7Head 로그인 ('상품별 매출흐름' 화면이 없으면 즐겨찾기에서 자동으로 엶)
실행 중에는 마우스·키보드를 만지지 마세요.
"""
import argparse
import datetime as dt
import os
import sys
import time

from pywinauto import Application
from pywinauto.keyboard import send_keys

BASE_DIR = r"C:\Users\PCuser\OneDrive\문서\COD\9.오클리\7.상품별 매출흐름"
VENDOR = "오클리"

# 저장 폴더 이름 -> Midas 현재매장 이름
STORE_MAP = {
    "1.잠실": "11.롯데잠실",
    "2.부산": "17.부산본점",
    "3.영등포": "16.영등포타임",
    "4.홍대": "05.홍대엑시트",
    "5.수원": "10.수원영통",
    "6.제주": "12.제주오클리",
    "7.용산": "19.용산아이파크",
}

# Midas '현재매장' 목록 순서 (목록에 매장이 추가되면 여기도 고쳐야 함)
STORE_LIST = ["02.프리미엄", "05.홍대엑시트", "10.수원영통", "11.롯데잠실", "12.제주오클리",
              "16.영등포타임", "17.부산본점", "18.클럽특판", "19.용산아이파크", "23.현대대구",
              "40.청주타이틀", "43.오클리창고", "45.온라인판매"]
# 아래 px 값은 모두 화면 배율 100% 기준. 실행 시 실제 창 크기 비율로 자동 환산함
# (노트북 125% 배율 등에서도 맞도록)
TOOLBAR_H_100 = 45                       # 'Standard' 툴바 높이
POPUP_H_100, POPUP_FIRST_Y, POPUP_ROW_H = 325, 8, 15   # 현재매장 목록 창 높이 / 첫 줄 중심 / 줄 간격
# 즐겨찾기 메뉴에서 '상품별 매출흐름' 위치 (맨 위 = 0). 즐겨찾기 순서를 바꾸면 여기도 고쳐야 함
FAV_INDEX, FAV_FIRST_Y, FAV_ROW_H = 0, 12, 22

LOG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "run_log.txt")


def select_folders(stores_arg):
    """'1,2' 같은 번호나 '잠실,부산' 같은 이름으로 매장 폴더 고르기 (비우면 전체)"""
    folders = list(STORE_MAP)
    if not stores_arg or not stores_arg.strip():
        return folders
    keys = [k.strip() for k in stores_arg.replace(" ", ",").split(",") if k.strip()]
    picked = [f for f in folders
              if any(f.startswith(k + ".") if k.isdigit() else k in f for k in keys)]
    if not picked:
        raise ValueError(f"매장 입력을 알아볼 수 없습니다: '{stores_arg}' (예: 1,2 또는 잠실,부산)")
    return picked


def log(msg):
    line = f"{dt.datetime.now():%Y-%m-%d %H:%M:%S} {msg}"
    print(line, flush=True)
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(line + "\n")


class Midas:
    def __init__(self):
        self.app = Application(backend="win32").connect(path="Midas7Head.exe")
        self.main = self.app.window(class_name="TMM")
        self.toolbar = self.main.child_window(class_name="TdxBarControl", title="Standard")

    # ---------- 공통 ----------
    def focus(self):
        self.main.set_focus()
        time.sleep(0.3)

    def form(self):
        f = self.main.child_window(class_name="TAggSaleTdItemDaysForm")
        f.wait("exists visible", timeout=15)
        return f

    def maximize(self):
        """창 크기와 상관없이 버튼이 모두 보이도록 Midas 창을 최대화"""
        if not self.main.is_maximized():
            log("Midas 창 최대화")
            self.main.maximize()
            time.sleep(1)
        self.focus()

    def ensure_form(self):
        """[상품별 매출흐름] 화면이 없으면 즐겨찾기 → 첫 번째 항목(상품별 매출흐름)으로 연다"""
        f = self.main.child_window(class_name="TAggSaleTdItemDaysForm")
        if f.exists(timeout=1):
            return
        log("상품별 매출흐름 화면 열기 (즐겨찾기)")
        self.focus()
        menu = self.app.window(class_name="TdxBarSubMenuControl")
        self._toolbar_click(50)  # '즐겨찾기' 버튼
        menu.wait("visible", timeout=5)
        s = self.toolbar.rectangle().height() / TOOLBAR_H_100
        menu.click_input(coords=(round(60 * s), round((FAV_FIRST_Y + FAV_ROW_H * FAV_INDEX) * s)))
        f.wait("exists visible", timeout=30)
        self.wait_idle(timeout=60)

    def current_store(self):
        return self.main.window_text().split(" Midas7")[0]

    def wait_idle(self, timeout=180):
        time.sleep(0.8)
        self.app.wait_cpu_usage_lower(threshold=2, timeout=timeout, usage_interval=0.5)

    def check_no_dialog(self):
        for w in self.app.windows(class_name="#32770"):
            if w.is_visible():
                raise RuntimeError(f"Midas에 열린 창이 있습니다: '{w.window_text()}' — 닫고 다시 실행하세요.")

    @staticmethod
    def _button(win, prefixes):
        for c in win.descendants(class_name="Button"):
            if c.is_visible() and c.window_text().startswith(prefixes):
                return c
        return None

    def cancel_dialogs(self):
        """실패 후 남은 저장 창 등을 취소로 닫음"""
        for w in self.app.windows(class_name="#32770"):
            if w.is_visible():
                btn = self._button(w, ("취소", "아니요"))
                if btn:
                    btn.click()
                    time.sleep(0.5)

    # ---------- 매장 전환 ----------
    def select_store(self, name):
        if self.current_store() == name:
            return
        target = STORE_LIST.index(name)
        shift = 0  # 잘못 눌렸을 때 보정할 줄 수
        for attempt in range(3):
            before = self.current_store()
            pop = self._open_store_popup()
            s = pop.rectangle().height() / POPUP_H_100  # 화면 배율
            row = target + shift
            pop.click_input(coords=(round(40 * s), round((POPUP_FIRST_Y + POPUP_ROW_H * row) * s)))
            for _ in range(60):
                time.sleep(0.25)
                if self.current_store() != before:
                    break
            got = self.current_store()
            if got == name:
                self.wait_idle(timeout=60)
                return
            log(f"  매장 선택 보정: 원하는 '{name}', 선택된 '{got}' (배율 {s:.2f})")
            if got in STORE_LIST and got != before:
                shift += target - STORE_LIST.index(got)
            if got != before:
                self.wait_idle(timeout=60)
        raise RuntimeError(f"매장 전환 실패: 원하는 '{name}', 현재 '{self.current_store()}'")

    def _toolbar_click(self, x_100, from_right=False):
        r = self.toolbar.rectangle()
        s = r.height() / TOOLBAR_H_100
        x = r.width() - round(x_100 * s) if from_right else round(x_100 * s)
        self.toolbar.click_input(coords=(x, r.height() // 2))

    def _open_store_popup(self):
        self.focus()
        pop = self.app.window(class_name="TdxBarPopupLookupControl")
        if not (pop.exists(timeout=0) and pop.is_visible()):
            self._toolbar_click(7, from_right=True)  # 툴바 오른쪽 끝 ▼
            pop.wait("visible", timeout=5)
        return pop

    # ---------- 조회 조건 ----------
    def _by_label(self, form, label_prefix, cls, index=0):
        lab = [c for c in form.descendants(class_name="TcxLabel")
               if c.window_text().startswith(label_prefix)][0]
        lr = lab.rectangle()
        cands = [c for c in form.descendants(class_name=cls)
                 if abs(c.rectangle().top - lr.top) < 8 and c.rectangle().left >= lr.left + 40]
        cands.sort(key=lambda c: c.rectangle().left)
        return cands[index]

    @staticmethod
    def _is_checked(cb):
        img = cb.capture_as_image()
        h = img.height
        blue = 0
        for x in range(2, min(h, img.width)):
            for y in range(2, h - 2):
                r, g, b = img.getpixel((x, y))[:3]
                if b > 150 and r < 120:
                    blue += 1
        return blue > 10

    def set_conditions(self):
        form = self.form()
        self.focus()
        vendor = self._by_label(form, "사입처", "TcxLookupComboBox").children()[0]
        if vendor.window_text() != VENDOR:
            vendor.click_input()
            time.sleep(0.2)
            send_keys("^a{BACKSPACE}")
            send_keys(VENDOR, pause=0.03)
            time.sleep(0.2)
            send_keys("{TAB}")
            time.sleep(0.3)
        if vendor.window_text() != VENDOR:
            raise RuntimeError(f"사입처 입력 실패: '{vendor.window_text()}'")
        for name in ["휴면상품제외", "내부바코드보기", "판매일자조회"]:
            cb = form.child_window(class_name="TcxCheckBox", title=name)
            if not self._is_checked(cb):
                cb.click_input()
                time.sleep(0.4)
            if not self._is_checked(cb):
                raise RuntimeError(f"체크 실패: {name}")

    def set_date(self, day):
        form = self.form()
        iso = day.strftime("%Y-%m-%d")
        for i in (0, 1):
            e = self._by_label(form, "판매시간", "TcxDateEdit", i).children()[0]
            if e.window_text().startswith(iso):
                continue  # 이미 맞는 날짜면 그대로 둠 (매장을 바꿔도 날짜는 유지됨)
            e.click_input()
            time.sleep(0.2)
            e.set_edit_text(iso)
            time.sleep(0.2)
            send_keys("{TAB}")
            time.sleep(0.3)
            if not e.window_text().startswith(iso):
                raise RuntimeError(f"날짜 입력 실패: '{e.window_text()}'")

    # ---------- 조회 / 저장 ----------
    def query(self):
        self.form().child_window(class_name="TcxButton", title_re=r".*\(F5\)").click_input()
        self.wait_idle()

    def export(self, path):
        self.form().child_window(class_name="TcxButton", title="엑셀(F9)").click_input()
        dlg = self.app.window(title="다른 이름으로 저장", class_name="#32770")
        dlg.wait("visible enabled ready", timeout=60)
        time.sleep(0.7)  # 저장 창이 완전히 뜰 때까지 여유
        edit = dlg.child_window(class_name="Edit", found_index=0)
        save_btn = dlg.child_window(title_re="저장.*", class_name="Button")
        edit.set_edit_text(path)
        time.sleep(0.3)
        if edit.window_text() != path:
            raise RuntimeError(f"저장 경로 입력 실패: '{edit.window_text()}'")
        # 저장 클릭 — 창이 닫힐 때까지 최대 4번 재시도 (클릭이 씹히는 경우 대비)
        for attempt in range(4):
            save_btn.click()
            t = time.time()
            while time.time() - t < 3:
                for w in self.app.windows(class_name="#32770"):
                    if w.is_visible() and w.window_text() != "다른 이름으로 저장":
                        yes = self._button(w, ("예",))  # 덮어쓰기 확인
                        if yes:
                            yes.click()
                if not dlg.exists(timeout=0):
                    break
                time.sleep(0.3)
            if not dlg.exists(timeout=0):
                break
            log(f"  저장 버튼 재시도 {attempt + 1}")
        else:
            raise RuntimeError("저장 창이 닫히지 않음")
        # 파일 쓰기 완료 대기 (크기가 2초간 변하지 않으면 완료)
        last, stable_since, t = -1, None, time.time()
        while time.time() - t < 180:
            size = os.path.getsize(path) if os.path.exists(path) else -1
            if size > 0 and size == last:
                if stable_since and time.time() - stable_since >= 2:
                    self.wait_idle(timeout=60)
                    return size
                stable_since = stable_since or time.time()
            else:
                stable_since = None
            last = size
            time.sleep(0.5)
        raise RuntimeError(f"파일 저장 확인 실패: {path}")


def parse_args():
    p = argparse.ArgumentParser()
    p.add_argument("--date", default="", help="시작일 YYYYMMDD 또는 기간 YYYYMMDD-YYYYMMDD (기본: 어제)")
    p.add_argument("--to", default=None, help="종료일 YYYYMMDD (기본: 시작일과 같음)")
    p.add_argument("--stores", default=None, help="예: 잠실,부산 (기본: 전체)")
    p.add_argument("--overwrite", action="store_true", help="같은 파일이 있으면 덮어쓰기")
    return p.parse_args()


def main():
    a = parse_args()
    a.date = a.date.strip().replace("~", "-") or (dt.date.today() - dt.timedelta(days=1)).strftime("%Y%m%d")
    if "-" in a.date:  # "20261201-20261207" 형식도 허용
        a.date, a.to = [s.strip() for s in a.date.split("-", 1)]
    start = dt.datetime.strptime(a.date, "%Y%m%d").date()
    end = dt.datetime.strptime(a.to, "%Y%m%d").date() if a.to else start
    days = [start + dt.timedelta(n) for n in range((end - start).days + 1)]
    folders = select_folders(a.stores)

    m = Midas()
    # 이전 실행이 남긴 저장 창이면 취소로 닫고, 그 외 창이 열려 있으면 중단
    for w in m.app.windows(class_name="#32770"):
        if w.is_visible() and w.window_text() == "다른 이름으로 저장":
            log("남아 있던 저장 창을 취소로 닫음")
            m.cancel_dialogs()
    m.check_no_dialog()
    m.maximize()
    m.ensure_form()
    log(f"시작: {a.date}~{end:%Y%m%d}, 매장 {len(folders)}곳, 현재매장 {m.current_store()}")

    ok, skipped, failed = 0, 0, []
    for folder in folders:
        store = STORE_MAP[folder]
        targets = []
        for d in days:
            path = os.path.join(BASE_DIR, folder, str(d.year), f"{d:%Y%m%d}.xls")
            if os.path.exists(path) and not a.overwrite:
                log(f"건너뜀(이미 있음): {path}")
                skipped += 1
            else:
                targets.append((d, path))
        if not targets:
            continue
        try:
            m.select_store(store)
            m.set_conditions()
        except Exception as e:
            log(f"실패 [{store}] 준비 단계: {e}")
            failed.extend(p for _, p in targets)
            continue
        for d, path in targets:
            try:
                os.makedirs(os.path.dirname(path), exist_ok=True)
                m.set_date(d)
                m.query()
                size = m.export(path)
                log(f"저장 [{store}] {d:%Y-%m-%d} -> {path} ({size // 1024}KB)")
                ok += 1
            except Exception as e:
                log(f"실패 [{store}] {d:%Y-%m-%d}: {e}")
                failed.append(path)
                m.cancel_dialogs()

    log(f"완료: 저장 {ok}, 건너뜀 {skipped}, 실패 {len(failed)}")
    for p in failed:
        log(f"  실패 파일: {p}")
    return 1 if failed else 0


if __name__ == "__main__":
    from pywinauto.application import ProcessNotFoundError
    from pywinauto.timings import TimeoutError as PwaTimeout
    from pywinauto.findwindows import ElementNotFoundError
    try:
        sys.exit(main())
    except ProcessNotFoundError:
        log("중단: Midas7Head가 실행되어 있지 않습니다. 실행·로그인 후 다시 시도하세요.")
    except (PwaTimeout, ElementNotFoundError):
        log("중단: [상품별 매출흐름] 화면을 열지 못했습니다. 즐겨찾기 맨 위가 '상품별 매출흐름'인지 확인하거나, 직접 연 뒤 다시 시도하세요.")
    except ValueError as e:
        log(f"중단: 입력이 잘못됐습니다 ({e}). 날짜 예: 20261208 또는 20261201-20261207 / 매장 예: 1,2")
    except RuntimeError as e:
        log(f"중단: {e}")
    sys.exit(1)
