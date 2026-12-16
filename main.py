"""GC Labs 검사 결과 조회용 데스크톱 화면."""

from datetime import datetime
from math import hypot
from pathlib import Path
from queue import Empty, Queue
import os
import subprocess
import sys
from threading import Event, Thread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


BG = "#f2f4f6"
INK = "#191f28"
MUTED = "#4e5968"
BLUE = "#3182f6"
FONT = "Apple SD Gothic Neo" if sys.platform == "darwin" else "맑은 고딕"


def _rounded_tile(root, fill, surface, radius=9):
    """Stretch the center of this tile while keeping its four corners intact."""
    size = 2 * radius + 1
    tile = tk.PhotoImage(master=root, width=size, height=size)
    inside = [channel // 257 for channel in root.winfo_rgb(fill)]
    outside = [channel // 257 for channel in root.winfo_rgb(surface)]
    for y in range(size):
        pixels = []
        for x in range(size):
            distance = hypot(x - radius, y - radius)
            coverage = min(1, max(0, radius + 0.5 - distance))
            rgb = [round(a + (b - a) * coverage) for a, b in zip(outside, inside)]
            pixels.append("#%02x%02x%02x" % tuple(rgb))
        tile.put("{" + " ".join(pixels) + "}", to=(0, y))
    return tile


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("GC Labs · 검사 결과 조회")
        icon = tk.PhotoImage(master=self, file=str(Path(__file__).with_name("assets") / "robot.png"))
        self.iconphoto(True, icon)
        self.configure(bg=BG)
        self.minsize(600, 640)
        self.geometry("760x740")
        self.last_output = None
        self.events = Queue()
        self.stop_requested = Event()
        self.running = self.closing = False
        self.fields = []
        self.status = tk.StringVar(value="조회 대기")
        self.source = tk.StringVar()
        self.destination = tk.StringVar()
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TEntry", padding=6, fieldbackground="#f9fafb",
                        bordercolor="#d1d6db", lightcolor="#d1d6db", darkcolor="#d1d6db")
        style.map("TEntry", bordercolor=[("focus", BLUE)])
        style.configure("TButton", font=(FONT, 10), background="#e5e8eb",
                        foreground=MUTED, borderwidth=0, padding=(12, 6))
        style.configure("Start.TButton", background=BLUE, foreground="white",
                        font=(FONT, 11, "bold"), padding=(24, 9))
        style.map("Start.TButton", background=[("disabled", "#d1d6db"), ("active", "#1b64da")])
        # Keep native ttk button bindings, focus and state-dependent colors.
        self.button_tiles = []
        for name, base, surface in [
            ("File.TButton", "TButton", "white"),
            ("Footer.TButton", "TButton", BG),
            ("Start.TButton", "Start.TButton", BG),
        ]:
            element = name + ".rounded"
            states = [(), ("disabled",), ("pressed",), ("active",)]
            tiles = [_rounded_tile(self, style.lookup(base, "background", state), surface)
                     for state in states]
            self.button_tiles.extend(tiles)
            style.element_create(element, "image", tiles[0],
                                 *[(state[0], tile) for state, tile in zip(states[1:], tiles[1:])],
                                 border=9, padding=0, sticky="nsew")
            style.layout(name, [(element, {"sticky": "nsew", "children": [
                ("Button.focus", {"sticky": "nsew", "children": [
                    ("Button.padding", {"sticky": "nsew", "children": [
                        ("Button.label", {"sticky": "nsew"})
                    ]})
                ]})
            ]})])
        style.configure("Horizontal.TProgressbar", background=BLUE, troughcolor="#e5e8eb",
                        borderwidth=0, thickness=6)

        header = tk.Frame(self, bg=BG)
        header.pack(fill="x", padx=24, pady=(16, 8))
        tk.Label(header, text="GC Labs", bg=BG, fg="#1b64da",
                 font=(FONT, 11, "bold")).pack(anchor="w")
        tk.Label(header, text="검사 결과 조회", bg=BG, fg=INK,
                 font=(FONT, 22, "bold")).pack(anchor="w")

        login = self._card("녹십자 로그인")
        self.user = self._field(login, 0, 0, "아이디")
        self.password = self._field(login, 0, 1, "비밀번호", show="●")

        self.show_pw = tk.BooleanVar()
        toggle = ttk.Checkbutton(login, text="비밀번호 표시", variable=self.show_pw,
                                 command=lambda: self.password.configure(show="" if self.show_pw.get() else "●"))
        toggle.grid(row=0, column=2, sticky="s", padx=(8, 0), pady=4)
        self.fields.append(toggle)

        files = self._card("환자 명단과 저장 위치")
        for i, (caption, variable, action) in enumerate([
            ("환자 명단", self.source, self._browse_roster),
            ("결과 파일", self.destination, self._browse_output),
        ]):
            tk.Label(files, text=caption, bg="white", fg=MUTED,
                     font=(FONT, 10)).grid(row=i, column=0, sticky="w", padx=(0, 8))
            path = ttk.Entry(files, textvariable=variable, state="readonly", font=(FONT, 10))
            path.grid(row=i, column=1, sticky="ew", pady=3)
            button = ttk.Button(files, style="File.TButton", text="파일 선택" if i == 0 else "위치 변경", command=action)
            button.grid(row=i, column=2, padx=(8, 0))
            self.fields.append(button)
        files.columnconfigure(1, weight=1)
        columns = tk.Frame(files, bg="white")
        columns.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(6, 0))
        self.chart = self._field(columns, 0, 0, "차트번호 열 이름", "차트번호")
        self.name = self._field(columns, 0, 1, "환자 이름 열 이름", "수신자명")

        self.days = self._field(columns, 0, 2, "종료일 (+일)", "4")

        footer = tk.Frame(self, bg=BG)
        footer.pack(side="bottom", fill="x", padx=24, pady=(4, 12))
        self.open_button = ttk.Button(footer, style="Footer.TButton", text="결과 파일 열기", command=self._open_result, state="disabled")
        self.open_button.pack(side="left")
        self.start = ttk.Button(footer, text="조회 시작", style="Start.TButton", command=self._start)
        self.start.pack(side="right")
        self.stop = ttk.Button(footer, style="Footer.TButton", text="조회 중단", command=self._stop, state="disabled")
        self.stop.pack(side="right", padx=8)

        activity = self._card("진행 현황", expand=True)
        tk.Label(activity, textvariable=self.status, bg="white", fg=MUTED,
                 font=(FONT, 10)).pack(anchor="w")
        self.progress = ttk.Progressbar(activity)
        self.progress.pack(fill="x", pady=(5, 8))
        scroll = ttk.Scrollbar(activity)
        scroll.pack(side="right", fill="y")
        self.log = tk.Text(activity, height=3, bg="#f9fafb", fg=MUTED, relief="flat",
                           padx=8, pady=5, font=(FONT, 10), state="disabled", wrap="word",
                           yscrollcommand=scroll.set)
        self.log.pack(fill="both", expand=True)
        scroll.configure(command=self.log.yview)
        self.user.focus_set()

    def _card(self, title, expand=False):
        panel = tk.Frame(self, bg="white", padx=16, pady=9)
        panel.pack(fill="both" if expand else "x", expand=expand, padx=24, pady=(0, 8))
        tk.Label(panel, text=title, font=(FONT, 13, "bold"), fg=INK,
                 bg="white").pack(anchor="w", pady=(0, 4))
        content = tk.Frame(panel, bg="white")
        content.pack(fill="both", expand=True)
        return content

    def _field(self, parent, row, column, caption, initial="", show=""):
        box = tk.Frame(parent, bg="white")
        box.grid(row=row, column=column, sticky="ew", padx=(8 if column else 0, 0))
        parent.columnconfigure(column, weight=1, uniform="fields")
        tk.Label(box, text=caption, bg="white", fg=MUTED, font=(FONT, 10)).pack(anchor="w")
        entry = ttk.Entry(box, font=(FONT, 10), show=show)
        entry.pack(fill="x")
        entry.insert(0, initial)
        self.fields.append(entry)
        return entry

    def _browse_roster(self):
        path = filedialog.askopenfilename(title="환자 명단 선택 (PDF 또는 Excel)",
                                          filetypes=[("환자 명단", "*.pdf *.xlsx *.xls")])
        if path:
            self.source.set(path)
            self._update_column_fields()
            self.destination.set(str(Path(path).with_name(Path(path).stem + "_결과.xlsx")))

    def _update_column_fields(self):
        is_pdf = Path(self.source.get()).suffix.lower() == ".pdf"
        for field in (self.chart, self.name):
            field.state(["disabled" if is_pdf else "!disabled"])

    def _browse_output(self):
        path = filedialog.asksaveasfilename(title="결과 저장 위치", defaultextension=".xlsx",
                                            filetypes=[("Excel 통합 문서", "*.xlsx")])
        if path:
            self.destination.set(path)

    def _open_result(self):
        try:
            if not self.last_output or not Path(self.last_output).is_file():
                raise FileNotFoundError("저장한 결과 파일을 찾을 수 없습니다.")
            if sys.platform == "win32":
                os.startfile(self.last_output)
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", self.last_output])
        except OSError as exc:
            messagebox.showwarning("결과 파일 열기", str(exc))

    def _start(self):
        user, password = self.user.get().strip(), self.password.get()
        source, dest = self.source.get(), self.destination.get()
        chart, name = self.chart.get().strip(), self.name.get().strip()
        try:
            offset = int(self.days.get())
            if offset < 0:
                raise ValueError
        except ValueError:
            return messagebox.showwarning("조회 기간", "종료일에 더할 일수를 0 이상의 정수로 입력해 주세요.")
        if not user or not password:
            return messagebox.showwarning("로그인 정보", "아이디와 비밀번호를 입력해 주세요.")
        if not source or not Path(source).is_file() or not dest:
            return messagebox.showwarning("파일 선택", "환자 명단과 결과 저장 위치를 선택해 주세요.")
        if Path(dest).exists() and Path(source).samefile(dest):
            return messagebox.showwarning("저장 위치", "환자 명단과 다른 파일을 선택해 주세요.")
        if Path(source).suffix.lower() != ".pdf" and (not chart or not name or chart == name):
            return messagebox.showwarning("열 이름", "명단의 차트번호 열과 이름 열을 확인해 주세요.")
        if Path(dest).exists() and not messagebox.askyesno("결과 파일 교체",
                f"{Path(dest).name} 파일을 이번 조회 결과로 덮어쓸까요?"):
            return

        self.open_button.state(["disabled"])
        self.last_output = None
        self.stop_requested.clear()
        self.running = True
        for widget in [self.start, *self.fields]:
            widget.state(["disabled"])
        self.stop.state(["!disabled"])
        self.progress["value"] = 0
        self.status.set("조회 준비 중")
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

        def run():
            try:
                from automation import run_automation
                saved = run_automation(user, password, source, chart, name, dest,
                               log_fn=lambda msg: self.events.put(("log", msg)),
                               progress_fn=lambda done, total: self.events.put(("progress", (done, total))),
                               stop_flag=self.stop_requested.is_set, days_offset=offset)
            except Exception as exc:
                self.events.put(("error", str(exc)))
            else:
                self.events.put(("saved", saved))

        Thread(target=run, daemon=True).start()
        self.after(40, self._poll)

    def _poll(self):
        while True:
            try:
                event, value = self.events.get_nowait()
            except Empty:
                self.after(80, self._poll)
                return
            if event == "log":
                self._write_log(value)
            elif event == "progress":
                done, total = value
                self.progress["value"] = 100 * done / total
                if not self.stop_requested.is_set():
                    self.status.set(f"{done} / {total}명 처리")
            else:
                self.running = False
                for widget in [self.start, *self.fields]:
                    widget.state(["!disabled"])
                self._update_column_fields()
                self.stop.state(["disabled"])
                if event == "error":
                    self.status.set("작업 오류")
                    self._write_log(value)
                    messagebox.showerror("작업 오류", value)
                elif value is None:
                    self.status.set("조회 전 중단 · 저장한 파일 없음")
                else:
                    self.last_output = value
                    self.open_button.state(["!disabled"])
                    self.status.set("처리한 명단 저장 완료" if self.stop_requested.is_set() else "결과 파일 저장 완료")
                    self._write_log(f"저장 위치  {value}")
                if self.closing:
                    self.destroy()
                return

    def _write_log(self, message):
        self.log.configure(state="normal")
        self.log.insert("end", f"{datetime.now():%H:%M:%S}  {message}\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _stop(self):
        self.stop_requested.set()
        self.stop.state(["disabled"])
        self.status.set("중단 요청 · 현재 작업 마무리 중")

    def _on_close(self):
        if self.running:
            self.closing = True
            self._stop()
        else:
            self.destroy()


if __name__ == "__main__":
    App().mainloop()
