"""
main.py — GC Labs 자동 조회 GUI
tkinter 기반, 일반 직원도 쉽게 사용 가능
"""

import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime

from automation import run_automation

# ─────────────────────────────────────────────
# 기본 설정값
# ─────────────────────────────────────────────
DEFAULT_COL_ID   = "고객ID"
DEFAULT_COL_NAME = "고객이름"


class App(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("GC Labs 검사결과 자동 조회")
        self.resizable(False, False)
        self._center_window(640, 620)
        self.configure(bg="#f4f6f9")

        self._stop_flag = False
        self._running   = False

        self._build_ui()

    # ─────────────────────────────────────────
    # 창 가운데 배치
    # ─────────────────────────────────────────
    def _center_window(self, w, h):
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x  = (sw - w) // 2
        y  = (sh - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ─────────────────────────────────────────
    # UI 구성
    # ─────────────────────────────────────────
    def _build_ui(self):
        PAD = {"padx": 20, "pady": 6}

        # ── 헤더 ──────────────────────────────
        header = tk.Frame(self, bg="#2a6496", height=56)
        header.pack(fill="x")
        tk.Label(
            header,
            text="🔬  GC Labs 검사결과 자동 조회",
            font=("맑은 고딕", 14, "bold"),
            bg="#2a6496", fg="white"
        ).pack(side="left", padx=20, pady=12)

        # ── 본문 프레임 ───────────────────────
        body = tk.Frame(self, bg="#f4f6f9")
        body.pack(fill="both", expand=True, padx=20, pady=10)

        # ── 로그인 섹션 ───────────────────────
        self._section(body, "🔑  로그인 정보")

        row_id = tk.Frame(body, bg="#f4f6f9")
        row_id.pack(fill="x", **PAD)
        tk.Label(row_id, text="아이디", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        # ✅ 수정: ttk.Entry → tk.Entry (font 파라미터 지원)
        self.entry_id = tk.Entry(row_id, width=28, font=("맑은 고딕", 10))
        self.entry_id.pack(side="left", padx=(4, 0))

        row_pw = tk.Frame(body, bg="#f4f6f9")
        row_pw.pack(fill="x", **PAD)
        tk.Label(row_pw, text="비밀번호", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        # ✅ 수정: ttk.Entry → tk.Entry (font 파라미터 지원)
        self.entry_pw = tk.Entry(row_pw, width=28, show="●",
                                 font=("맑은 고딕", 10))
        self.entry_pw.pack(side="left", padx=(4, 0))

        # ── 파일 섹션 ─────────────────────────
        self._section(body, "📂  파일 설정")

        row_file = tk.Frame(body, bg="#f4f6f9")
        row_file.pack(fill="x", **PAD)
        tk.Label(row_file, text="고객 엑셀", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        self.var_excel = tk.StringVar()
        tk.Entry(row_file, textvariable=self.var_excel, width=30,
                 font=("맑은 고딕", 9), state="readonly",
                 readonlybackground="#e8ecf0").pack(side="left", padx=(4, 6))
        ttk.Button(row_file, text="찾아보기",
                   command=self._browse_excel).pack(side="left")

        row_out = tk.Frame(body, bg="#f4f6f9")
        row_out.pack(fill="x", **PAD)
        tk.Label(row_out, text="저장 위치", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        self.var_output = tk.StringVar()
        tk.Entry(row_out, textvariable=self.var_output, width=30,
                 font=("맑은 고딕", 9), state="readonly",
                 readonlybackground="#e8ecf0").pack(side="left", padx=(4, 6))
        ttk.Button(row_out, text="찾아보기",
                   command=self._browse_output).pack(side="left")

        # ── 컬럼명 섹션 ───────────────────────
        self._section(body, "⚙️  엑셀 컬럼명 (기본값 그대로 사용 가능)")

        row_col = tk.Frame(body, bg="#f4f6f9")
        row_col.pack(fill="x", **PAD)
        tk.Label(row_col, text="고객ID 컬럼", width=10, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        self.entry_col_id = tk.Entry(row_col, width=14, font=("맑은 고딕", 10))
        self.entry_col_id.insert(0, DEFAULT_COL_ID)
        self.entry_col_id.pack(side="left", padx=(4, 20))

        tk.Label(row_col, text="이름 컬럼", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        self.entry_col_name = tk.Entry(row_col, width=14, font=("맑은 고딕", 10))
        self.entry_col_name.insert(0, DEFAULT_COL_NAME)
        self.entry_col_name.pack(side="left", padx=(4, 0))

        # ── 진행률 ────────────────────────────
        self._section(body, "📊  진행 현황")

        self.var_progress_label = tk.StringVar(value="대기 중...")
        tk.Label(body, textvariable=self.var_progress_label,
                 bg="#f4f6f9", font=("맑은 고딕", 9), fg="#555").pack(
            anchor="w", padx=20)

        self.progress = ttk.Progressbar(body, length=580, mode="determinate")
        self.progress.pack(padx=20, pady=(2, 6))

        # ── 로그 창 ───────────────────────────
        log_frame = tk.Frame(body, bg="#f4f6f9")
        log_frame.pack(fill="both", expand=True, padx=20, pady=(0, 6))

        self.log_text = tk.Text(
            log_frame, height=9, state="disabled",
            font=("Consolas", 9), bg="#1e1e1e", fg="#d4d4d4",
            relief="flat", bd=0, wrap="word"
        )
        scrollbar = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

        # ── 버튼 영역 ─────────────────────────
        btn_frame = tk.Frame(self, bg="#f4f6f9")
        btn_frame.pack(fill="x", padx=20, pady=(0, 16))

        self.btn_start = tk.Button(
            btn_frame, text="🚀  조회 시작", font=("맑은 고딕", 11, "bold"),
            bg="#2a6496", fg="white", relief="flat",
            activebackground="#1e4d6b", activeforeground="white",
            padx=20, pady=8, cursor="hand2",
            command=self._start
        )
        self.btn_start.pack(side="left", padx=(0, 10))

        self.btn_stop = tk.Button(
            btn_frame, text="⛔  중단", font=("맑은 고딕", 11),
            bg="#c0392b", fg="white", relief="flat",
            activebackground="#922b21", activeforeground="white",
            padx=20, pady=8, cursor="hand2",
            state="disabled",
            command=self._stop
        )
        self.btn_stop.pack(side="left")

    # ─────────────────────────────────────────
    # 섹션 구분선 + 레이블
    # ─────────────────────────────────────────
    def _section(self, parent, text):
        tk.Frame(parent, bg="#dde4ed", height=1).pack(
            fill="x", padx=20, pady=(10, 2))
        tk.Label(parent, text=text, bg="#f4f6f9",
                 font=("맑은 고딕", 9, "bold"), fg="#2a6496").pack(
            anchor="w", padx=20)

    # ─────────────────────────────────────────
    # 파일 탐색
    # ─────────────────────────────────────────
    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title="고객 엑셀 파일 선택",
            filetypes=[("Excel 파일", "*.xlsx *.xls"), ("모든 파일", "*.*")]
        )
        if path:
            self.var_excel.set(path)
            base = os.path.splitext(path)[0]
            self.var_output.set(f"{base}_결과.xlsx")

    def _browse_output(self):
        path = filedialog.asksaveasfilename(
            title="결과 저장 위치",
            defaultextension=".xlsx",
            filetypes=[("Excel 파일", "*.xlsx")]
        )
        if path:
            self.var_output.set(path)

    # ─────────────────────────────────────────
    # 로그 출력
    # ─────────────────────────────────────────
    def _log(self, msg: str):
        def _write():
            self.log_text.configure(state="normal")
            ts = datetime.now().strftime("%H:%M:%S")
            self.log_text.insert("end", f"[{ts}] {msg}\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.after(0, _write)

    # ─────────────────────────────────────────
    # 진행률 업데이트
    # ─────────────────────────────────────────
    def _update_progress(self, current, total):
        def _update():
            pct = int(current / total * 100)
            self.progress["value"] = pct
            self.var_progress_label.set(
                f"{current} / {total} 명 처리 중... ({pct}%)")
        self.after(0, _update)

    # ─────────────────────────────────────────
    # 조회 시작
    # ─────────────────────────────────────────
    def _start(self):
        uid      = self.entry_id.get().strip()
        pw       = self.entry_pw.get().strip()
        excel    = self.var_excel.get().strip()
        out      = self.var_output.get().strip()
        col_id   = self.entry_col_id.get().strip()
        col_name = self.entry_col_name.get().strip()

        if not uid or not pw:
            messagebox.showwarning("입력 오류", "아이디와 비밀번호를 입력해주세요.")
            return
        if not excel or not os.path.exists(excel):
            messagebox.showwarning("입력 오류", "고객 엑셀 파일을 선택해주세요.")
            return
        if not out:
            messagebox.showwarning("입력 오류", "저장 위치를 선택해주세요.")
            return

        self._stop_flag = False
        self._running   = True
        self.btn_start.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        self.progress["value"] = 0
        self.var_progress_label.set("시작 중...")

        def _run():
            try:
                run_automation(
                    user_id=uid,
                    password=pw,
                    excel_path=excel,
                    col_id=col_id,
                    col_name=col_name,
                    output_path=out,
                    log_fn=self._log,
                    progress_fn=self._update_progress,
                    stop_flag=lambda: self._stop_flag,
                )
                if not self._stop_flag:
                    self.after(0, lambda: (
                        self.var_progress_label.set("✅ 완료!"),
                        messagebox.showinfo("완료", f"저장 완료!\n\n{out}")
                    ))
            except Exception as e:
                self._log(f"❌ 오류 발생: {e}")
                self.after(0, lambda: messagebox.showerror("오류", str(e)))
            finally:
                self._running = False
                self.after(0, lambda: (
                    self.btn_start.configure(state="normal"),
                    self.btn_stop.configure(state="disabled"),
                ))

        threading.Thread(target=_run, daemon=True).start()

    # ─────────────────────────────────────────
    # 중단
    # ─────────────────────────────────────────
    def _stop(self):
        if self._running:
            self._stop_flag = True
            self._log("⛔ 중단 요청... 현재 고객 완료 후 멈춥니다.")
            self.btn_stop.configure(state="disabled")


# ─────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
