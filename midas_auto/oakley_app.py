"""
오클리 매출흐름 자동화 — 창 프로그램 (바탕화면 아이콘에서 실행)
검은 창 버전(오클리_매출흐름_다운로드.bat)과 같은 6단계를 같은 규칙으로 실행합니다.

  pythonw oakley_app.py                     # 보통 실행
  python  oakley_app.py --shot 파일.png --demo   # 화면 캡처 (시험용, 아무것도 실행하지 않음)
"""
import argparse
import ctypes
import datetime as dt
import os
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import messagebox, ttk

HERE = os.path.dirname(os.path.abspath(__file__))
PY = os.path.join(os.path.dirname(sys.executable), "python.exe")
BASE_DIR = r"C:\Users\PCuser\OneDrive\문서\COD\9.오클리\7.상품별 매출흐름"
STORES = ["1.잠실", "2.부산", "3.영등포", "4.홍대", "5.수원", "6.제주", "7.용산"]
LAST_RUN = os.path.join(HERE, "last_run.txt")
FILE_RE = re.compile(r"^(\d{8})\.xls$", re.I)

STEPS = ["Midas 다운로드", "엑셀 새로고침", "2026값·보고용 이어 붙이기",
         "raw 폴더로 이동", "슬랙 보고", "구글 시트"]
GAUGE_W = 260  # 전체 진행 게이지 길이(픽셀)
# 색
NAVY, BG, CARD, MUTED = "#1f2a44", "#f3f5f9", "#ffffff", "#6b7280"
OK, RUN, FAIL, SKIP = "#16a34a", "#2563eb", "#dc2626", "#9ca3af"
FONT = "맑은 고딕"


def mmss(secs):
    secs = int(round(secs))
    return f"{secs // 60}분 {secs % 60:02d}초" if secs >= 60 else f"{secs}초"


def latest_done():
    """매장 폴더(2026, raw, raw\\2026)에 있는 가장 최근 일일 파일 날짜 — 매장 중 가장 늦은 곳 기준"""
    per = []
    for s in STORES:
        best = None
        for sub in ("2026", "raw", os.path.join("raw", "2026")):
            d = os.path.join(BASE_DIR, s, sub)
            if not os.path.isdir(d):
                continue
            for f in os.listdir(d):
                m = FILE_RE.match(f)
                if m:
                    day = dt.datetime.strptime(m.group(1), "%Y%m%d").date()
                    best = day if best is None or day > best else best
        if best:
            per.append(best)
    return min(per) if per else None


def read_last_run():
    try:
        with open(LAST_RUN, encoding="utf-8-sig") as f:
            return f.readline().strip() or "기록 없음"
    except OSError:
        return "기록 없음"


def midas_running():
    out = subprocess.run(["tasklist"], capture_output=True, text=True,
                         creationflags=subprocess.CREATE_NO_WINDOW).stdout
    return "midas" in out.lower()


class App:
    def __init__(self, root, demo=False):
        self.root, self.demo = root, demo
        self.q = queue.Queue()
        self.running = False
        root.title("오클리 매출흐름 자동화")
        root.configure(bg=BG)
        root.resizable(False, True)  # 위아래 길이만 조절
        self._style()
        self._build()
        self.suggest()
        root.after(100, self.poll)

    # ---------- 화면 ----------
    def _style(self):
        st = ttk.Style()
        st.theme_use("vista")  # 윈도우 기본 체크박스(✓)
        st.configure(".", font=(FONT, 10), background=CARD)
        st.configure("Card.TFrame", background=CARD)
        st.configure("Bg.TFrame", background=BG)
        st.configure("TCheckbutton", background=CARD)
        st.configure("TRadiobutton", background=CARD)
        st.configure("Head.TLabel", background=CARD, font=(FONT, 10, "bold"), foreground=NAVY)
        st.configure("Muted.TLabel", background=CARD, foreground=MUTED, font=(FONT, 9))
        st.configure("Small.TButton", font=(FONT, 9), padding=(10, 4))

    def _card(self, parent, title, grow=False):
        outer = ttk.Frame(parent, style="Card.TFrame", padding=(16, 9))
        outer.pack(fill="both" if grow else "x", expand=grow, padx=16, pady=(0, 8))
        ttk.Label(outer, text=title, style="Head.TLabel").grid(row=0, column=0, sticky="w", pady=(0, 6))
        return outer

    def _relayout(self):
        """창 높이에 맞춰: 넉넉하면 내용을 늘려 채우고(기록 칸이 커짐), 모자라면 스크롤바를 보여줌"""
        cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
        need = self.body.winfo_reqheight()
        self.canvas.itemconfigure(self.body_id, width=cw, height=max(ch, need))
        self.canvas.configure(scrollregion=(0, 0, cw, max(ch, need)))
        if need > ch + 1:
            if not self.vbar.winfo_ismapped():
                self.vbar.pack(side="right", fill="y", before=self.canvas)
        elif self.vbar.winfo_ismapped():
            self.vbar.pack_forget()
            self.canvas.yview_moveto(0)

    def _wheel(self, e):
        """마우스 휠: 진행 기록 위에서는 기록을, 그 밖에서는 화면 전체를 스크롤"""
        if str(e.widget).startswith(str(self.logbox)):
            return
        if self.vbar.winfo_ismapped():
            self.canvas.yview_scroll(int(-e.delta / 120), "units")

    def _build(self):
        head = tk.Frame(self.root, bg=NAVY)
        head.pack(fill="x")
        tk.Label(head, text="오클리 매출흐름 자동화", bg=NAVY, fg="white",
                 font=(FONT, 15, "bold")).pack(anchor="w", padx=18, pady=(14, 0))
        self.last_lbl = tk.Label(head, text="마지막 실행: " + read_last_run(), bg=NAVY, fg="#c7d0e6",
                                 font=(FONT, 9))
        self.last_lbl.pack(anchor="w", padx=18, pady=(2, 14))

        # 아래 버튼 줄은 창 맨 아래에 고정 (내용은 그 사이에서 스크롤)
        self.foot = ttk.Frame(self.root, style="Bg.TFrame")
        self.foot.pack(side="bottom", fill="x", padx=16, pady=(8, 12))

        # 가운데: 스크롤되는 영역
        mid = tk.Frame(self.root, bg=BG)
        mid.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(mid, bg=BG, highlightthickness=0, bd=0)
        self.vbar = ttk.Scrollbar(mid, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.body = tk.Frame(self.canvas, bg=BG)
        self.body_id = self.canvas.create_window(0, 0, window=self.body, anchor="nw")
        self.body.bind("<Configure>", lambda e: self._relayout())
        self.canvas.bind("<Configure>", lambda e: self._relayout())
        self.root.bind_all("<MouseWheel>", self._wheel)
        tk.Frame(self.body, bg=BG, height=12).pack()

        # 날짜
        c = self._card(self.body, "날짜")
        self.mode = tk.StringVar(value="range")
        f = ttk.Frame(c, style="Card.TFrame")
        f.grid(row=1, column=0, sticky="w")
        ttk.Radiobutton(f, text="어제", value="yesterday", variable=self.mode).grid(row=0, column=0, padx=(0, 16))
        ttk.Radiobutton(f, text="기간", value="range", variable=self.mode).grid(row=0, column=1)
        self.d1, self.d2 = tk.StringVar(), tk.StringVar()
        ttk.Entry(f, textvariable=self.d1, width=11, justify="center").grid(row=0, column=2, padx=(8, 4))
        ttk.Label(f, text="~").grid(row=0, column=3)
        ttk.Entry(f, textvariable=self.d2, width=11, justify="center").grid(row=0, column=4, padx=4)
        ttk.Button(f, text="추천 날짜", style="Small.TButton", command=self.suggest).grid(row=0, column=5, padx=(8, 0))
        self.hint = ttk.Label(c, text="", style="Muted.TLabel")
        self.hint.grid(row=2, column=0, sticky="w", pady=(6, 0))

        # 매장
        c = self._card(self.body, "매장")
        f = ttk.Frame(c, style="Card.TFrame")
        f.grid(row=1, column=0, sticky="w")
        self.store_vars = []
        for i, s in enumerate(STORES):
            v = tk.BooleanVar(value=True)
            self.store_vars.append(v)
            ttk.Checkbutton(f, text=s.split(".", 1)[1], variable=v).grid(row=0, column=i, padx=(0, 12))

        # 단계
        c = self._card(self.body, "실행할 단계")
        f = ttk.Frame(c, style="Card.TFrame")
        f.grid(row=1, column=0, sticky="w")
        self.opt = {k: tk.BooleanVar(value=v) for k, v in
                    [("refresh", True), ("append", True), ("slack", True), ("gsheet", True), ("overwrite", False)]}
        for i, (k, t) in enumerate([("refresh", "새로고침"), ("append", "이어 붙이기 · raw 이동"),
                                    ("slack", "슬랙 보고"), ("gsheet", "구글 시트"),
                                    ("overwrite", "받은 파일 다시 받기")]):
            ttk.Checkbutton(f, text=t, variable=self.opt[k]).grid(row=i // 3, column=i % 3, sticky="w",
                                                                    padx=(0, 18), pady=2)

        # 실행 버튼
        b = ttk.Frame(self.body, style="Bg.TFrame")
        b.pack(fill="x", padx=16, pady=(2, 10))
        self.run_btn = tk.Button(b, text="▶  실행", command=self.start, font=(FONT, 12, "bold"),
                                 bg=NAVY, fg="white", activebackground="#2d3b5e", activeforeground="white",
                                 disabledforeground="#dbe1ee", relief="flat", padx=46, pady=9, cursor="hand2")
        self.run_btn.pack()
        tk.Label(b, text="실행 중에는 마우스·키보드를 만지지 마세요", bg=BG, fg=MUTED,
                 font=(FONT, 9)).pack(pady=(6, 0))

        # 진행 단계
        c = self._card(self.body, "진행 상황")
        f = ttk.Frame(c, style="Card.TFrame")
        f.grid(row=1, column=0, sticky="w")
        self.step_lbls = []
        for i, name in enumerate(STEPS):
            l = tk.Label(f, text=f"○  {i + 1}. {name}", bg=CARD, fg=SKIP, font=(FONT, 10), anchor="w", width=30)
            l.grid(row=i // 3, column=i % 3, sticky="w", pady=2)
            self.step_lbls.append(l)
        # 제목 오른쪽: 1~6단계 전체 진행 게이지
        gf = tk.Frame(c, bg=CARD)
        gf.grid(row=0, column=0, sticky="e", pady=(0, 6))
        self.gauge = tk.Canvas(gf, width=GAUGE_W, height=12, bg="#e5e7eb", highlightthickness=0, bd=0)
        self.gauge.pack(side="left")
        self.gauge_lbl = tk.Label(gf, text="0 / 6", bg=CARD, fg=MUTED, font=(FONT, 9), width=12, anchor="e")
        self.gauge_lbl.pack(side="left")
        self.step_state = ["wait"] * len(STEPS)
        self.time_lbl = tk.Label(c, text="아직 실행 전", bg=CARD, fg=MUTED, font=(FONT, 9), anchor="w")
        self.time_lbl.grid(row=2, column=0, sticky="w", pady=(6, 0))

        # 기록
        c = self._card(self.body, "진행 기록", grow=True)  # 창을 키우면 이 칸이 같이 커짐
        self.logbox = tk.Text(c, height=8, width=74, font=("Consolas", 9), bg="#0f172a", fg="#e2e8f0",
                              relief="flat", padx=8, pady=6, wrap="none")
        c.columnconfigure(0, weight=1)
        c.rowconfigure(1, weight=1)
        self.logbox.grid(row=1, column=0, sticky="nsew")
        for tag, color in [("ok", "#4ade80"), ("bad", "#f87171"), ("dim", "#94a3b8"), ("head", "#93c5fd")]:
            self.logbox.tag_configure(tag, foreground=color)
        self.logbox.configure(state="disabled")

        # 아래 버튼
        b = self.foot
        self.undo_btn = ttk.Button(b, text="되돌리기 (마지막 이어 붙이기 전으로)", style="Small.TButton",
                                   command=self.undo)
        self.undo_btn.pack(side="left")
        ttk.Button(b, text="데이터 폴더 열기", style="Small.TButton",
                   command=lambda: os.startfile(BASE_DIR)).pack(side="right")
        ttk.Button(b, text="실행 기록 파일", style="Small.TButton",
                   command=lambda: os.startfile(os.path.join(HERE, "run_log.txt"))).pack(side="right", padx=6)

    # ---------- 도우미 ----------
    def suggest(self):
        y = dt.date.today() - dt.timedelta(days=1)
        last = latest_done()
        if last is None or last >= y:
            self.d1.set(y.isoformat()); self.d2.set(y.isoformat())
            self.mode.set("yesterday")
            self.hint.configure(text=f"어제({y:%m/%d})까지 받은 파일이 있습니다" if last and last >= y
                                else "받은 파일 기록이 없어 어제로 설정")
        else:
            start = last + dt.timedelta(days=1)
            self.d1.set(start.isoformat()); self.d2.set(y.isoformat())
            self.mode.set("yesterday" if start == y else "range")
            n = (y - start).days + 1
            self.hint.configure(text=f"마지막으로 받은 날짜 {last:%m/%d} → 추천 {start:%m/%d}~{y:%m/%d} ({n}일)")

    def write_log(self, line):
        tag = None
        clean = re.sub(r"실패 0", "", line)  # '실패 0'은 정상
        if re.search(r"중단|실패|오류|Traceback|Error", clean):
            tag = "bad"
        elif re.search(r"붙임|완료|저장 \[|→ raw|전송 완료|닫음", line):
            tag = "ok"
        elif line.startswith("■"):
            tag = "head"
        elif "건너뜀" in line:
            tag = "dim"
        self.logbox.configure(state="normal")
        self.logbox.insert("end", line + "\n", tag)
        self.logbox.see("end")
        self.logbox.configure(state="disabled")

    def update_gauge(self):
        """끝난 단계(완료·실패·건너뜀) 수 + 진행 중 단계 절반으로 게이지를 채움"""
        n = len(STEPS)
        done = sum(s in ("ok", "fail", "skip") for s in self.step_state)
        running = "run" in self.step_state
        frac = (done + (0.5 if running else 0)) / n
        if "fail" in self.step_state:
            color = FAIL
        elif done == n:
            color = OK
        else:
            color = RUN
        self.gauge.delete("all")
        if frac > 0:
            self.gauge.create_rectangle(0, 0, round(GAUGE_W * frac), 12, fill=color, width=0)
        self.gauge_lbl.configure(text=f"{done} / {n}  ·  {round(frac * 100)}%",
                                 fg=color if frac > 0 else MUTED)

    def set_step(self, i, state, secs=None):
        icon, color = {"run": ("▶", RUN), "ok": ("✔", OK), "fail": ("✖", FAIL),
                       "skip": ("–", SKIP), "wait": ("○", SKIP)}[state]
        self.step_state[i] = state
        self.update_gauge()
        took = f"  {mmss(secs)}" if secs is not None else ""
        self.step_lbls[i].configure(text=f"{icon}  {i + 1}. {STEPS[i]}{took}", fg=color,
                                    font=(FONT, 10, "bold" if state in ("run", "fail") else "normal"))

    def tick(self):
        """실행 중 1초마다 경과 시간 갱신"""
        if not self.running:
            return
        self.time_lbl.configure(text=f"시작 {self.t_start:%H:%M:%S}  ·  경과 {mmss(time.time() - self.t0)}",
                                fg=RUN)
        self.root.after(1000, self.tick)

    def poll(self):
        try:
            while True:
                kind, *a = self.q.get_nowait()
                if kind == "log":
                    self.write_log(a[0])
                elif kind == "step":
                    self.set_step(*a)
                elif kind == "done":
                    self.finish(*a)
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    # ---------- 실행 ----------
    def date_arg(self):
        if self.mode.get() == "yesterday":
            return ""
        try:
            a = dt.date.fromisoformat(self.d1.get().strip())
            b = dt.date.fromisoformat(self.d2.get().strip())
        except ValueError:
            raise ValueError("날짜는 2026-12-09 처럼 입력해 주세요")
        if a > b:
            raise ValueError("시작 날짜가 끝 날짜보다 늦습니다")
        if b >= dt.date.today():
            raise ValueError("오늘 이후 날짜는 받을 수 없습니다 (어제까지)")
        return f"{a:%Y%m%d}" if a == b else f"{a:%Y%m%d}-{b:%Y%m%d}"

    def start(self):
        if self.running:
            return
        try:
            date = self.date_arg()
        except ValueError as e:
            messagebox.showwarning("날짜 확인", str(e))
            return
        picked = [str(i + 1) for i, v in enumerate(self.store_vars) if v.get()]
        if not picked:
            messagebox.showwarning("매장 확인", "매장을 하나 이상 골라주세요")
            return
        if not midas_running():
            messagebox.showwarning("Midas 확인", "Midas7Head가 실행 중이 아닙니다.\n로그인한 뒤 다시 실행해 주세요.")
            return
        stores = "" if len(picked) == len(STORES) else ",".join(picked)
        o = {k: v.get() for k, v in self.opt.items()}
        self.running = True
        self.run_btn.configure(state="disabled", text="실행 중…")
        self.undo_btn.configure(state="disabled")
        for i in range(len(STEPS)):
            self.set_step(i, "wait")
        self.logbox.configure(state="normal"); self.logbox.delete("1.0", "end"); self.logbox.configure(state="disabled")
        self.t0, self.t_start = time.time(), dt.datetime.now()
        self.tick()
        threading.Thread(target=self.work, args=(date, stores, o), daemon=True).start()

    def run_script(self, name, args):
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
        p = subprocess.Popen([PY, os.path.join(HERE, name)] + args, cwd=HERE, env=env,
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                             creationflags=subprocess.CREATE_NO_WINDOW)
        for raw in p.stdout:
            line = raw.decode("utf-8", "replace").rstrip()
            if line:
                self.q.put(("log", line))
        return p.wait() == 0

    def step(self, i, name, args):
        self.q.put(("step", i, "run"))
        self.q.put(("log", f"■ {i + 1}. {STEPS[i]}  ({dt.datetime.now():%H:%M:%S} 시작)"))
        t = time.time()
        ok = self.run_script(name, args)
        self.q.put(("step", i, "ok" if ok else "fail", time.time() - t))
        return ok

    def skip(self, i, why=""):
        self.q.put(("step", i, "skip"))
        if why:
            self.q.put(("log", f"■ {i + 1}. {STEPS[i]} — {why}"))

    def work(self, date, stores, o):
        """검은 창 버전(.bat)과 같은 규칙"""
        fail = kfail = False
        sargs = ["--stores", stores] if stores else []
        dargs = ["--date", date] if date else []
        if not self.step(0, "oakley_sales_flow.py", dargs + sargs + (["--overwrite"] if o["overwrite"] else [])):
            fail = True
        if o["refresh"]:
            fail |= not self.step(1, "refresh_workbooks.py", sargs)
        else:
            self.skip(1)
        if o["append"]:
            fail |= not self.step(2, "append_values.py", sargs)
            if not o["refresh"]:
                self.skip(3, "새로고침을 안 해서 옮기지 않음")
            elif fail:
                self.skip(3, "앞 단계 실패로 옮기지 않음")
            else:
                fail |= not self.step(3, "move_to_raw.py", sargs)
        else:
            self.skip(2); self.skip(3)
        if not o["slack"]:
            self.skip(4)
        elif fail:
            self.skip(4, "앞 단계 실패로 보내지 않음")
        else:
            kfail = not self.step(4, "slack_report.py", dargs + ["--send"])  # 슬랙 실패는 구글 시트를 막지 않음
        if not (o["append"] and o["gsheet"]):
            self.skip(5)
        elif fail:
            self.skip(5, "앞 단계 실패로 붙이지 않음 (다음 실행 때 빠진 날짜부터 붙음)")
        else:
            fail |= not self.step(5, "gsheet_append.py", ["--send"])
        fail |= kfail
        y = (dt.date.today() - dt.timedelta(days=1)).strftime("%Y%m%d")
        rec = (f"{dt.datetime.now():%Y-%m-%d %H:%M} / 데이터 {date or y} / "
               f"{'매장 ' + stores if stores else '전체 매장'} / {'실패 있음' if fail else '완료'}")
        with open(LAST_RUN, "w", encoding="utf-8") as f:
            f.write(rec + "\n")
        self.q.put(("done", fail, rec))

    def finish(self, fail, rec):
        self.running = False
        took = mmss(time.time() - self.t0)
        self.time_lbl.configure(text=f"시작 {self.t_start:%H:%M:%S}  →  끝 {dt.datetime.now():%H:%M:%S}  ·  총 {took}",
                                fg=FAIL if fail else OK)
        self.write_log(f"■ {'실패 있음' if fail else '모두 완료'}  ({dt.datetime.now():%H:%M:%S}, 총 {took})")
        self.run_btn.configure(state="normal", text="▶  실행")
        self.undo_btn.configure(state="normal")
        self.last_lbl.configure(text="마지막 실행: " + rec)
        self.suggest()
        if fail:
            messagebox.showerror("확인 필요", "실패한 단계가 있습니다.\n빨간 단계와 진행 기록을 확인해 주세요.")
        else:
            messagebox.showinfo("완료", "모든 단계가 끝났습니다.")

    def undo(self):
        if self.running:
            return
        if not messagebox.askyesno("되돌리기",
                                   "매장별 2026.xlsx와 전매장 보고용을\n마지막 이어 붙이기 전 상태로 되돌립니다.\n"
                                   "(열려 있는 매장·보고용 엑셀은 저장하지 않고 닫힙니다)\n\n"
                                   "구글 시트와 슬랙은 되돌려지지 않습니다. 진행할까요?"):
            return
        self.undo_btn.configure(state="disabled")

        def go():
            self.q.put(("log", "■ 되돌리기"))
            ok = self.run_script("restore_backup.py", [])
            self.q.put(("log", "되돌리기 완료" if ok else "되돌리기 실패 — 위 기록 확인"))
            self.root.after(0, lambda: self.undo_btn.configure(state="normal"))
        threading.Thread(target=go, daemon=True).start()

    # ---------- 시험용 ----------
    def fill_demo(self):
        for i, (s, t) in enumerate([("ok", 245), ("ok", 42), ("run", None), ("wait", None), ("wait", None),
                                    ("wait", None)]):
            self.set_step(i, s, t)
        self.time_lbl.configure(text="시작 15:36:12  ·  경과 4분 58초", fg=RUN)
        for line in ["■ 1. Midas 다운로드",
                     "2026-12-12 15:38:43 저장 [10.수원영통] 2026-12-11 -> ...\\5.수원\\2026\\20261211.xls",
                     "2026-12-12 15:40:06 완료: 저장 21, 건너뜀 0, 실패 0",
                     "■ 2. 엑셀 새로고침",
                     "2026-12-12 15:40:48 새로고침 완료: 성공 7, 실패 0",
                     "■ 3. 2026값·보고용 이어 붙이기",
                     "2026-12-12 15:40:50   [1.잠실] 이미 있는 날짜는 건너뜀: 2026-12-08",
                     "2026-12-12 15:40:50 붙임 [1.잠실] 잠실 2026.xlsx: 2026값 4943~4957행 (15행)"]:
            self.write_log(line)


def work_area_height():
    """작업 표시줄을 뺀 화면 높이(픽셀)"""
    import ctypes.wintypes as wt
    r = wt.RECT()
    ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(r), 0)  # SPI_GETWORKAREA
    return r.bottom - r.top


def fit_to_screen(root, app, height=None):
    """처음 창 크기: 내용 전체 높이, 단 작업 표시줄에 가리지 않게. 높이는 마우스로 조절 가능"""
    root.update_idletasks()
    w = app.body.winfo_reqwidth()
    app.canvas.configure(width=w, height=app.body.winfo_reqheight())
    root.update_idletasks()
    full_w = root.winfo_reqwidth() + 18  # 스크롤바 자리
    full_h = root.winfo_reqheight()
    h = height or min(full_h, work_area_height() - 50)  # 50: 제목줄·여백
    root.minsize(full_w, 360)
    root.geometry(f"{full_w}x{h}")
    root.update_idletasks()
    app._relayout()


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--shot", help="창을 이 파일로 캡처하고 종료 (시험용)")
    p.add_argument("--demo", action="store_true", help="진행 화면 예시 채우기 (시험용)")
    p.add_argument("--height", type=int, help="창 높이 지정 (시험용)")
    a = p.parse_args()
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # 노트북 125% 배율에서도 글자가 흐리지 않게
    except Exception:
        pass
    root = tk.Tk()
    app = App(root, demo=a.demo)
    if a.demo:
        app.fill_demo()
    if a.shot:
        fit_to_screen(root, app, a.height)

        def shot():
            from PIL import ImageGrab
            root.update()
            x, y = root.winfo_rootx(), root.winfo_rooty()
            ImageGrab.grab(bbox=(x, y, x + root.winfo_width(), y + root.winfo_height())).save(a.shot)
            root.destroy()
        root.attributes("-topmost", True)
        root.after(1500, shot)
    else:
        fit_to_screen(root, app)
        print_size = os.environ.get("OAKLEY_SIZE")
        if print_size:
            print(root.winfo_width(), root.winfo_height(), root.winfo_screenwidth(), root.winfo_screenheight())
            root.destroy()
            return
        # 화면 위쪽 가운데에 띄움
        x = max(0, (root.winfo_screenwidth() - root.winfo_width()) // 2)
        root.geometry(f"+{x}+5")
    root.mainloop()


if __name__ == "__main__":
    main()
