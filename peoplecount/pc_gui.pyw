"""피플카운팅 입력 - 프로그램 화면 (바탕화면 아이콘에서 실행)"""
import datetime as dt
import os
import queue
import shutil
import sys
import tempfile
import threading
import time
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import ttk

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE))
import pc_daily  # noqa: E402

FONT = "맑은 고딕"
C_BG, C_CARD, C_LINE = "#f4f6f9", "#ffffff", "#e3e7ee"
C_HEAD, C_TEXT, C_SUB = "#1f3a5f", "#1d2433", "#6b7385"
C_OK, C_RUN, C_FAIL, C_SKIP = "#1e8e3e", "#1a73e8", "#d93025", "#9aa0a6"
KR = "월화수목금토일"

STEPS = [("camera", "카메라 연결 (1F · 2F)"), ("excel", "엑셀 열기"), ("input", "엑셀 입력"),
         ("capture", "캡쳐 (일요일분 주간 · 말일분 월간 히트맵)"),
         ("save", "엑셀 저장"), ("gsheet", "구글 시트 PC01 반영"), ("weather", "구글 시트 기온 반영")]
ICON = {"wait": ("○", C_SKIP), "run": ("●", C_RUN), "ok": ("✔", C_OK),
        "fail": ("✖", C_FAIL), "skip": ("–", C_SKIP)}


def fmt_secs(s):
    s = int(round(s))
    return f"{s // 60}분 {s % 60:02d}초" if s >= 60 else f"{s}초"


def kday(d):
    return f"{d:%m/%d}({KR[d.weekday()]})"


def read_status():
    """디스크 파일 기준: 엑셀 PC1 마지막 입력일, 구글 시트 마지막 입력일, 마지막 실행 기록"""
    out = {"last_run": "기록 없음", "excel": None, "gsheet": None, "temp": None, "err": []}
    lr = HERE / "last_run.txt"
    if lr.exists():
        out["last_run"] = lr.read_text(encoding="utf-8").strip()
    try:
        import openpyxl
        tmp = Path(tempfile.gettempdir()) / "pc_status_copy.xlsx"
        shutil.copy2(pc_daily.XLSX, tmp)
        wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
        last = None
        for row in wb["PC1"].iter_rows(min_row=2, max_col=2, values_only=True):
            if row[0] and row[1] not in (None, ""):
                last = dt.datetime.strptime(str(row[0])[:8], "%y.%m.%d").date()
        wb.close()
        tmp.unlink(missing_ok=True)
        out["excel"] = last
    except Exception as e:
        out["err"].append(f"엑셀 상태 읽기 실패: {e}")
    try:
        import pc_gsheet
        info = pc_gsheet.call(pc_gsheet.gs_config(), {"action": "info"})
        out["gsheet"] = dt.date.fromisoformat(info["lastFilled"]) if info.get("lastFilled") else None
        t = pc_gsheet.call(pc_gsheet.gs_config(), {"action": "info", "tab": "TEMP"})
        if t.get("tab") != "기온":
            out["temp"] = "앱스크립트 새 버전 배포 필요"
        else:
            out["temp"] = dt.date.fromisoformat(t["lastFilled"]) if t.get("lastFilled") else None
    except Exception as e:
        out["err"].append(f"구글 시트 상태 읽기 실패: {e}")
    return out


try:                                   # 화면 배율(125% 등)에서 글자가 흐리지 않게
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("피플카운팅 입력")
        self.configure(bg=C_BG)
        k = self.winfo_fpixels("1i") / 96   # 배율에 맞춰 창 크기도 키움
        h = min(int(800 * k), self.winfo_screenheight() - int(90 * k))   # 작업 표시줄에 안 가리게
        self.geometry(f"{int(580 * k)}x{h}+40+10")
        self.minsize(int(520 * k), int(620 * k))
        self.q = queue.Queue()
        self.running = False
        self.excel_last = None
        self._style()
        self._build()
        self.after(100, self._poll)
        self.refresh_status()

    # ---------- 모양 ----------
    def _style(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("Run.TButton", font=(FONT, 12, "bold"), foreground="white", background=C_RUN,
                    borderwidth=0, padding=(10, 10))
        s.map("Run.TButton", background=[("disabled", "#a8c7fa"), ("active", "#1765cc")])
        s.configure("Sub.TButton", font=(FONT, 9), padding=(8, 4))
        s.configure("TCombobox", padding=4)
        s.configure("Horizontal.TProgressbar", troughcolor=C_LINE, background=C_RUN, thickness=6)

    def _card(self, parent, **pack):
        f = tk.Frame(parent, bg=C_CARD, highlightbackground=C_LINE, highlightthickness=1)
        f.pack(fill="x", padx=16, **pack)
        return f

    def _build(self):
        head = tk.Frame(self, bg=C_HEAD)
        head.pack(fill="x")
        tk.Label(head, text="피플카운팅 입력", font=(FONT, 16, "bold"), fg="white", bg=C_HEAD
                 ).pack(anchor="w", padx=18, pady=(14, 0))
        tk.Label(head, text="명동 밀리오레 1F · 2F   카메라 → 엑셀 → 구글 시트", font=(FONT, 9),
                 fg="#c9d6ea", bg=C_HEAD).pack(anchor="w", padx=18, pady=(0, 12))

        # 상태 카드
        st = self._card(self, pady=(14, 0))
        self.lbl = {}
        for i, (k, name) in enumerate([("last_run", "마지막 실행"), ("excel", "엑셀 입력"),
                                       ("gsheet", "구글 시트"), ("temp", "기온 탭")]):
            tk.Label(st, text=name, font=(FONT, 9), fg=C_SUB, bg=C_CARD, width=10, anchor="w"
                     ).grid(row=i, column=0, sticky="w", padx=(14, 4), pady=3)
            self.lbl[k] = tk.Label(st, text="확인 중…", font=(FONT, 10), fg=C_TEXT, bg=C_CARD, anchor="w")
            self.lbl[k].grid(row=i, column=1, sticky="w", pady=3)
        st.grid_columnconfigure(1, weight=1)
        tk.Frame(st, bg=C_CARD, height=6).grid(row=4, column=0)

        # 날짜 선택 + 실행
        rn = self._card(self, pady=(10, 0))
        row = tk.Frame(rn, bg=C_CARD)
        row.pack(fill="x", padx=14, pady=(12, 6))
        tk.Label(row, text="채울 날짜", font=(FONT, 10, "bold"), fg=C_TEXT, bg=C_CARD).pack(side="left")
        self.range_lbl = tk.Label(row, text="", font=(FONT, 10), fg=C_TEXT, bg=C_CARD)
        self.range_lbl.pack(side="left", padx=(10, 4))
        self.until = ttk.Combobox(row, state="readonly", width=20, font=(FONT, 10))
        self.until.pack(side="left")
        self.until.bind("<<ComboboxSelected>>", lambda e: self._update_range())
        self.hint = tk.Label(rn, text="", font=(FONT, 8), fg=C_SUB, bg=C_CARD, anchor="w", justify="left")
        self.hint.pack(fill="x", padx=14)
        self.btn = ttk.Button(rn, text="실행", style="Run.TButton", command=self.start)
        self.btn.pack(fill="x", padx=14, pady=(8, 14))

        # 단계
        sp = self._card(self, pady=(10, 0))
        self.step_w = {}
        self.step_tm = {}
        self.step_t0 = {}
        self.t0 = None
        for k, name in STEPS:
            r = tk.Frame(sp, bg=C_CARD)
            r.pack(fill="x", padx=14, pady=3)
            ic = tk.Label(r, text="○", font=(FONT, 11, "bold"), fg=C_SKIP, bg=C_CARD, width=2)
            ic.pack(side="left")
            tx = tk.Label(r, text=name, font=(FONT, 10), fg=C_SUB, bg=C_CARD, anchor="w")
            tx.pack(side="left", fill="x")
            tm = tk.Label(r, text="", font=(FONT, 9), fg=C_SUB, bg=C_CARD, anchor="e")
            tm.pack(side="right")
            self.step_w[k] = (ic, tx, name)
            self.step_tm[k] = tm
        tk.Frame(sp, bg=C_CARD, height=4).pack()
        self.pb = ttk.Progressbar(sp, mode="determinate", value=0, style="Horizontal.TProgressbar")
        self.pb.pack(fill="x", padx=14, pady=(2, 2))
        self.elapsed = tk.Label(sp, text="", font=(FONT, 9), fg=C_SUB, bg=C_CARD, anchor="e")
        self.elapsed.pack(fill="x", padx=14, pady=(0, 10))

        bot = tk.Frame(self, bg=C_BG)            # 아래 버튼은 먼저 붙여야 창이 작아도 안 잘림
        bot.pack(side="bottom", fill="x", padx=16, pady=12)

        # 기록
        lg = tk.Frame(self, bg=C_BG)
        lg.pack(fill="both", expand=True, padx=16, pady=(10, 0))
        tk.Label(lg, text="자세한 기록", font=(FONT, 9, "bold"), fg=C_SUB, bg=C_BG).pack(anchor="w")
        box = tk.Frame(lg, bg=C_CARD, highlightbackground=C_LINE, highlightthickness=1)
        box.pack(fill="both", expand=True, pady=(4, 0))
        self.log = tk.Text(box, font=("Consolas", 9), bg=C_CARD, fg=C_TEXT, relief="flat",
                           wrap="word", height=8, padx=8, pady=6, state="disabled")
        sb = ttk.Scrollbar(box, command=self.log.yview)
        self.log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.log.pack(fill="both", expand=True)
        self.log.tag_configure("warn", foreground=C_FAIL)

        ttk.Button(bot, text="엑셀 열기", style="Sub.TButton",
                   command=lambda: os.startfile(pc_daily.XLSX)).pack(side="right")
        ttk.Button(bot, text="백업 폴더", style="Sub.TButton",
                   command=self._open_backup).pack(side="right", padx=6)
        ttk.Button(bot, text="상태 새로고침", style="Sub.TButton",
                   command=self.refresh_status).pack(side="left")

    # ---------- 상태 ----------
    def refresh_status(self):
        for k in self.lbl:
            self.lbl[k].config(text="확인 중…", fg=C_SUB)
        self.btn.state(["disabled"])
        threading.Thread(target=lambda: self.q.put(("status", read_status())), daemon=True).start()

    def _show_status(self, s):
        self.lbl["last_run"].config(text=s["last_run"], fg=C_FAIL if "실패" in s["last_run"] else C_TEXT)
        ex, gs = s["excel"], s["gsheet"]
        self.lbl["excel"].config(text=f"{kday(ex)}까지" if ex else "알 수 없음", fg=C_TEXT if ex else C_FAIL)
        if gs:
            same = ex and gs >= ex
            self.lbl["gsheet"].config(text=f"{kday(gs)}까지" + ("" if same else "  · 엑셀보다 늦음, 실행하면 맞춰짐"),
                                      fg=C_TEXT if same else C_RUN)
        else:
            self.lbl["gsheet"].config(text="알 수 없음", fg=C_FAIL)
        tp = s["temp"]
        if isinstance(tp, dt.date):
            self.lbl["temp"].config(text=f"{kday(tp)}까지", fg=C_TEXT)
        else:
            self.lbl["temp"].config(text=tp or "알 수 없음", fg=C_FAIL)
        for e in s["err"]:
            self._log("! " + e, warn=True)
        self.excel_last = ex
        yest = dt.date.today() - dt.timedelta(days=1)
        opts = []
        if ex:
            d = ex + dt.timedelta(days=1)
            while d <= yest:
                opts.append(d)
                d += dt.timedelta(days=1)
        self.opts = opts
        if opts:
            self.until.config(values=[kday(d) + (" 어제" if d == yest else "") for d in opts], state="readonly")
            self.until.current(len(opts) - 1)
        else:
            self.until.config(values=["새로 넣을 날짜 없음"], state="disabled")
            self.until.current(0)
        self._update_range()
        if not self.running:
            self.btn.state(["!disabled"])

    def _update_range(self):
        if not self.opts:
            self.range_lbl.config(text="")
            self.hint.config(text="이미 어제까지 들어가 있어요. 실행하면 저장·구글 시트 확인만 해요.")
            return
        end = self.opts[self.until.current()]
        self.range_lbl.config(text=f"{kday(self.opts[0])}  ~")
        n = (end - self.opts[0]).days + 1
        weeks = len({(d - dt.timedelta(days=d.weekday())) for d in self.opts[:n]})
        msg = f"{n}일 채움."
        if any(d.weekday() == 0 for d in self.opts[:n]):
            msg += " 월요일이 있어 새 주로 넘어가요."
        if any(d.day == 1 for d in self.opts[:n]):
            msg += " 1일이 있어 새 달로 넘어가요."
        if weeks > 2:
            msg += "\n두 주 넘게 한 번에 채우면 중간 주 weekly 표는 캡쳐할 수 없어요. 일요일까지 끊어서 하세요."
        self.hint.config(text=msg, fg=C_FAIL if weeks > 2 else C_SUB)

    # ---------- 실행 ----------
    def start(self):
        if self.running:
            return
        self.running = True
        self.btn.state(["disabled"])
        self.btn.config(text="실행 중…")
        self.until.config(state="disabled")
        self.step_t0 = {}
        for k, _ in STEPS:
            self._step(k, "wait", None)
            self.step_tm[k].config(text="")
        self.log.config(state="normal")
        self.log.delete("1.0", "end")
        self.log.config(state="disabled")
        self.pb.config(mode="indeterminate")
        self.pb.start(12)
        self.t0 = time.monotonic()
        self._log(f"시작 {dt.datetime.now():%Y-%m-%d %H:%M:%S}")
        self._tick()
        until = self.opts[self.until.current()] if self.opts else None
        threading.Thread(target=self._worker, args=(until,), daemon=True).start()

    def _worker(self, until):
        import pythoncom
        pythoncom.CoInitialize()
        rc = 1
        try:
            rc = pc_daily.run(until, log=lambda m: self.q.put(("log", m)),
                              step=lambda k, s, t="": self.q.put(("step", k, s, t)))
        except Exception as e:
            self.q.put(("log", "! 오류: " + "".join(traceback.format_exception_only(type(e), e)).strip()))
            self.q.put(("log", traceback.format_exc()))
        finally:
            pythoncom.CoUninitialize()
            self.q.put(("done", rc))

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "log":
                    self._log(m[1], warn=m[1].lstrip().startswith("!"))
                elif m[0] == "step":
                    self._step(m[1], m[2], m[3])
                elif m[0] == "status":
                    self._show_status(m[1])
                elif m[0] == "done":
                    self._done(m[1])
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _step(self, key, state, text):
        ic, tx, name = self.step_w[key]
        sym, col = ICON[state]
        ic.config(text=sym, fg=col)
        tx.config(text=text or name, fg=C_TEXT if state in ("run", "ok") else (C_FAIL if state == "fail" else C_SUB))
        if state == "run":
            self.step_t0.setdefault(key, time.monotonic())
        elif state in ("ok", "fail") and key in self.step_t0:
            self.step_tm[key].config(text=fmt_secs(time.monotonic() - self.step_t0[key]),
                                     fg=C_FAIL if state == "fail" else C_SUB)

    def _tick(self):
        """실행 중 1초마다 경과 시간과 진행 중인 단계 시간을 갱신"""
        if not self.running or self.t0 is None:
            return
        now = time.monotonic()
        self.elapsed.config(text=f"경과 {fmt_secs(now - self.t0)}", fg=C_RUN)
        for k, t0 in self.step_t0.items():
            if self.step_w[k][0].cget("text") == ICON["run"][0]:
                self.step_tm[k].config(text=fmt_secs(now - t0), fg=C_RUN)
        self.after(1000, self._tick)

    def _done(self, rc):
        self.pb.stop()
        self.pb.config(mode="determinate", value=100 if rc == 0 else 0)
        self.running = False
        took = time.monotonic() - self.t0
        for k, _ in STEPS:                       # 끝까지 못 간 단계는 실패로
            if self.step_w[k][0].cget("text") == ICON["run"][0]:
                self._step(k, "fail", None)
        pc_daily.write_last_run(rc == 0, fmt_secs(took))
        self.elapsed.config(text=f"걸린 시간 {fmt_secs(took)}", fg=C_OK if rc == 0 else C_FAIL)
        self.btn.config(text="다시 실행")
        self._log("─" * 40)
        self._log(f"끝 {dt.datetime.now():%H:%M:%S} · 걸린 시간 {fmt_secs(took)}")
        self._log("완료되었습니다." if rc == 0 else "! 확인할 것이 있어요. 위 빨간 줄을 보세요.", warn=rc != 0)
        self.refresh_status()

    def _log(self, msg, warn=False):
        self.log.config(state="normal")
        self.log.insert("end", f"{dt.datetime.now():%H:%M:%S}  {msg}\n", "warn" if warn else ())
        self.log.see("end")
        self.log.config(state="disabled")

    def _open_backup(self):
        d = HERE / "backup"
        d.mkdir(exist_ok=True)
        os.startfile(d)


if __name__ == "__main__":
    App().mainloop()
