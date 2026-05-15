"""
main.py
=======
GC Labs 검사결과 자동 조회 - GUI(화면) 파일

이 파일이 하는 일:
  - tkinter 라이브러리로 GUI 창을 만들고 표시
  - 사용자가 입력한 아이디/비밀번호/파일 경로를 받아
    automation.py의 run_automation() 함수를 호출
  - 조회 진행 상황을 실시간 로그와 프로그레스바로 표시

tkinter: 파이썬에 기본 내장된 GUI 라이브러리 (별도 설치 불필요)
"""

# ── 파이썬 기본 내장 라이브러리 ──────────────────────────────────────────
import os          # 파일 경로 처리 (확장자 제거, 파일 존재 확인 등)
import threading   # 멀티스레딩: 조회 작업을 별도 스레드에서 실행 (GUI 멈춤 방지)
import tkinter as tk                         # GUI 기본 모듈 (창, 버튼, 레이블 등)
from tkinter import ttk, filedialog, messagebox
# ttk: 더 세련된 스타일의 위젯 (프로그레스바, 스크롤바 등)
# filedialog: 파일 열기/저장 대화상자
# messagebox: 알림/경고/오류 팝업창
from datetime import datetime  # 현재 시간 표시 (로그 타임스탬프용)

# ── 같은 프로젝트의 자동화 모듈 가져오기 ───────────────────────────────
from automation import run_automation  # automation.py의 메인 실행 함수


# ══════════════════════════════════════════════════════════════════════════
# 기본 설정값 상수
# - 엑셀 파일의 실제 헤더명과 일치해야 함
# - GUI 입력창의 초기값으로 사용됨
# ══════════════════════════════════════════════════════════════════════════
DEFAULT_COL_ID   = "차트번호"  # 고객 엑셀의 차트번호 컬럼 헤더명
DEFAULT_COL_NAME = "수신자명"  # 고객 엑셀의 수신자명 컬럼 헤더명


# ══════════════════════════════════════════════════════════════════════════
# App 클래스 — 전체 GUI 앱
# - tk.Tk를 상속받아 메인 창 역할을 하는 클래스
# - 클래스: 관련된 데이터(변수)와 기능(함수)을 하나로 묶는 파이썬 문법
# ══════════════════════════════════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        """
        앱 초기화 함수
        - __init__: 클래스 인스턴스가 생성될 때 자동으로 호출되는 함수
        - super().__init__(): 부모 클래스(tk.Tk)의 초기화 실행 (창 생성)
        """
        super().__init__()

        # 창 제목 설정
        self.title("GC Labs 검사결과 자동 조회")

        # 창 크기 조절 가능 여부 설정 (True, True = 가로/세로 모두 조절 가능)
        self.resizable(True, True)

        # 최소 창 크기 지정 (이보다 작게는 줄어들지 않음)
        self.minsize(700, 700)

        # 초기 창 크기 설정 및 화면 가운데 배치
        self._center_window(760, 740)

        # 배경색 설정 (연한 회색)
        self.configure(bg="#f4f6f9")

        # ── 앱 상태 변수 ──────────────────────────────────────────────
        # 중단 버튼을 눌렀는지 여부 (False=실행중, True=중단요청)
        self._stop_flag = False
        # 현재 조회가 실행 중인지 여부
        self._running = False

        # 창이 닫힐 때(X 버튼) 브라우저도 함께 종료하기 위한 핸들러 등록
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        # UI 구성 함수 호출
        self._build_ui()


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _center_window — 창을 화면 정중앙에 배치
    # ─────────────────────────────────────────────────────────────────
    def _center_window(self, w, h):
        """
        창을 화면 가운데에 배치하는 함수

        매개변수:
            w (int): 창 너비 (픽셀)
            h (int): 창 높이 (픽셀)
        """
        # update_idletasks(): 창 크기/위치 계산이 완료될 때까지 강제 업데이트
        self.update_idletasks()

        sw = self.winfo_screenwidth()   # 모니터 전체 너비
        sh = self.winfo_screenheight()  # 모니터 전체 높이

        # 창의 좌상단 좌표 계산 (화면 중앙에 창이 오도록)
        x = (sw - w) // 2  # // 정수 나눗셈
        y = (sh - h) // 2

        # geometry: "너비x높이+x좌표+y좌표" 형식으로 창 크기/위치 설정
        self.geometry(f"{w}x{h}+{x}+{y}")


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _build_ui — 전체 UI 구성
    # ─────────────────────────────────────────────────────────────────
    def _build_ui(self):
        """
        GUI의 모든 위젯(버튼, 입력창, 레이블 등)을 생성하고 배치하는 함수
        앱 시작 시 __init__에서 한 번 호출됨

        레이아웃 구조:
            [헤더 - 파란 배너]
            [body 프레임]
                [로그인 정보 섹션] - 아이디, 비밀번호
                [파일 설정 섹션]  - 엑셀 파일 경로, 저장 위치
                [컬럼명 섹션]     - 차트번호/이름 컬럼명 입력
                [진행 현황 섹션]  - 진행률 레이블 + 프로그레스바
                [로그 창]         - 실시간 작업 로그
            [버튼 영역] - 조회 시작 / 중단
        """

        # PAD: 여러 곳에 반복 사용하는 여백 설정을 딕셔너리로 저장
        # **PAD 로 함수 인자에 풀어서 사용 (예: pack(**PAD) = pack(padx=20, pady=6))
        PAD = {"padx": 16, "pady": 6}

        # ── 헤더 (파란 배너) ──────────────────────────────────────────
        # tk.Frame: 다른 위젯을 담는 컨테이너 역할의 프레임
        header = tk.Frame(self, bg="#2a6496", height=56)
        # pack(fill="x"): 가로 방향으로 꽉 채워서 배치
        header.pack(fill="x")

        tk.Label(
            header,
            text="GC Labs 검사결과 자동 조회",
            font=("맑은 고딕", 14, "bold"),
            bg="#2a6496",   # 배경색 (헤더와 동일하게)
            fg="white"      # 글자색
        ).pack(side="left", padx=20, pady=12)
        # side="left": 왼쪽 정렬로 배치

        # ── 본문 프레임 ───────────────────────────────────────────────
        # expand=True: 창 크기가 늘어날 때 같이 늘어남
        body = tk.Frame(self, bg="#f4f6f9")
        body.pack(fill="both", expand=True, padx=20, pady=10)

        # ══ 로그인 정보 섹션 ══════════════════════════════════════════
        self._section(body, "녹십자 로그인 정보")  # 섹션 구분선 + 제목

        # 아이디 입력 행
        row_id = tk.Frame(body, bg="#f4f6f9")
        row_id.pack(fill="x", **PAD)
        tk.Label(row_id, text="아이디", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        # tk.Entry: 한 줄 텍스트 입력창
        # width=28: 입력창 가로 크기 (문자 수 단위)
        self.entry_id = tk.Entry(row_id, width=28, font=("맑은 고딕", 10))
        self.entry_id.pack(side="left", padx=(4, 0))

        # 비밀번호 입력 행
        row_pw = tk.Frame(body, bg="#f4f6f9")
        row_pw.pack(fill="x", **PAD)
        tk.Label(row_pw, text="비밀번호", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        # show="●": 입력한 텍스트를 ● 로 가려서 표시 (비밀번호 마스킹)
        self.entry_pw = tk.Entry(row_pw, width=28, show="●",
                                 font=("맑은 고딕", 10))
        self.entry_pw.pack(side="left", padx=(4, 0))

        # ══ 파일 설정 섹션 ════════════════════════════════════════════
        self._section(body, "검사 명단 파일 설정")

        # 고객 엑셀 파일 선택 행
        row_file = tk.Frame(body, bg="#f4f6f9")
        row_file.pack(fill="x", **PAD)
        tk.Label(row_file, text="고객 엑셀", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")

        # tk.StringVar: 위젯과 연결된 문자열 변수 (값이 바뀌면 위젯에 자동 반영)
        self.var_excel = tk.StringVar()
        # state="readonly": 직접 입력 불가, 찾아보기 버튼으로만 변경 가능
        tk.Entry(row_file, textvariable=self.var_excel, width=30,
                 font=("맑은 고딕", 9), state="readonly",
                 readonlybackground="#e8ecf0").pack(side="left", padx=(4, 6))
        # command=self._browse_excel: 버튼 클릭 시 _browse_excel 메서드 호출
        ttk.Button(row_file, text="찾아보기",
                   command=self._browse_excel).pack(side="left")

        # 결과 저장 위치 선택 행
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

        # ══ 컬럼명 설정 섹션 ══════════════════════════════════════════
        self._section(body, "엑셀 컬럼명 (기본값 : 차트번호 | 수신자명 )")

        row_col = tk.Frame(body, bg="#f4f6f9")
        row_col.pack(fill="x", **PAD)

        # 차트번호 컬럼명 입력창
        tk.Label(row_col, text="차트번호 컬럼", width=10, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        self.entry_col_id = tk.Entry(row_col, width=14, font=("맑은 고딕", 10))
        # insert(0, 값): 입력창에 초기값 삽입 (0=맨 앞 위치)
        self.entry_col_id.insert(0, DEFAULT_COL_ID)
        self.entry_col_id.pack(side="left", padx=(4, 20))

        # 수신자명 컬럼명 입력창
        tk.Label(row_col, text="이름 컬럼", width=8, anchor="w",
                 bg="#f4f6f9", font=("맑은 고딕", 10)).pack(side="left")
        self.entry_col_name = tk.Entry(row_col, width=14, font=("맑은 고딕", 10))
        self.entry_col_name.insert(0, DEFAULT_COL_NAME)
        self.entry_col_name.pack(side="left", padx=(4, 0))

        # ══ 진행 현황 섹션 ════════════════════════════════════════════
        self._section(body, "진행 현황")

        # 진행 상태 텍스트 레이블
        self.var_progress_label = tk.StringVar(value="대기 중...")
        tk.Label(body, textvariable=self.var_progress_label,
                 bg="#f4f6f9", font=("맑은 고딕", 9), fg="#555").pack(
            anchor="w", padx=20)

        # 프로그레스바 (진행률 막대)
        # mode="determinate": 0~100 사이 값으로 채워지는 일반 진행바
        self.progress = ttk.Progressbar(body, mode="determinate")
        # fill="x": 창 가로 크기에 맞게 자동으로 늘어남
        self.progress.pack(fill="x", padx=20, pady=(2, 6))

        # ══ 로그 창 ══════════════════════════════════════════════════
        # 실시간 작업 로그를 표시하는 어두운 테마 텍스트 창
        log_frame = tk.Frame(body, bg="#f4f6f9")
        log_frame.pack(fill="both", expand=True, padx=20, pady=(0, 6))

        # tk.Text: 여러 줄 텍스트를 표시하는 위젯
        # state="disabled": 사용자가 직접 편집 불가 (코드에서만 수정)
        self.log_text = tk.Text(
            log_frame, height=9, state="disabled",
            font=("Consolas", 9),   # 고정폭 폰트 (로그 정렬용)
            bg="#1e1e1e",           # 어두운 배경 (VSCode 스타일)
            fg="#d4d4d4",           # 밝은 글자색
            relief="flat", bd=0,   # 테두리 없앰
            wrap="word"            # 단어 단위로 줄바꿈
        )
        # 스크롤바 연결
        scrollbar = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

        # ══ 버튼 영역 ════════════════════════════════════════════════
        btn_frame = tk.Frame(self, bg="#f4f6f9")
        btn_frame.pack(fill="x", padx=20, pady=(6, 20))

        # 조회 시작 버튼
        self.btn_start = tk.Button(
            btn_frame,
            text="조회 시작",
            font=("맑은 고딕", 13, "bold"),
            bg="#2a6496",              # 버튼 배경색 (파란색)
            fg="white",                # 버튼 글자색
            relief="flat",             # 버튼 테두리 스타일 (평평하게)
            activebackground="#1e4d6b", # 클릭 시 배경색
            activeforeground="white",
            padx=30, pady=12,          # 버튼 내부 여백 (크게 설정)
            cursor="hand2",            # 마우스 오버 시 손가락 커서
            command=self._start        # 클릭 시 실행할 함수
        )
        self.btn_start.pack(side="left", padx=(0, 12))

        # 중단 버튼 (초기에는 비활성화)
        self.btn_stop = tk.Button(
            btn_frame,
            text="조회 중단",
            font=("맑은 고딕", 13),
            bg="#c0392b",              # 빨간색
            fg="white",
            relief="flat",
            activebackground="#922b21",
            activeforeground="white",
            padx=30, pady=12,
            cursor="hand2",
            state="disabled",          # 초기 상태: 비활성화 (조회 시작 후 활성화됨)
            command=self._stop
        )
        self.btn_stop.pack(side="left")


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _section — 섹션 구분선 + 제목 레이블 생성
    # ─────────────────────────────────────────────────────────────────
    def _section(self, parent, text):
        """
        UI 섹션을 구분하는 얇은 선과 제목을 추가하는 헬퍼 함수

        매개변수:
            parent : 위젯을 추가할 부모 프레임
            text   : 섹션 제목 텍스트
        """
        # 구분선 (높이 1px 프레임)
        tk.Frame(parent, bg="#dde4ed", height=1).pack(
            fill="x", padx=20, pady=(10, 2))
        # 섹션 제목
        tk.Label(parent, text=text, bg="#f4f6f9",
                 font=("맑은 고딕", 9, "bold"), fg="#2a6496").pack(
            anchor="w", padx=20)  # anchor="w": 왼쪽 정렬


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _browse_excel — 고객 엑셀 파일 선택 다이얼로그
    # ─────────────────────────────────────────────────────────────────
    def _browse_excel(self):
        """
        파일 탐색기를 열어 고객 엑셀 파일을 선택하는 함수
        파일 선택 시 저장 위치도 자동으로 설정됨 (같은 폴더, _결과 접미사)
        """
        path = filedialog.askopenfilename(
            title="고객 엑셀 파일 선택",
            # filetypes: 파일 탐색기에서 보여줄 파일 형식 필터
            filetypes=[("Excel 파일", "*.xlsx *.xls"), ("모든 파일", "*.*")]
        )
        if path:  # 파일을 선택했을 때만 실행 (취소하면 path가 빈 문자열)
            self.var_excel.set(path)

            # 저장 위치를 자동 설정: 같은 폴더에 "_결과.xlsx" 파일명으로
            # 예: C:/Users/.../20260509.xlsx → C:/Users/.../20260509_결과.xlsx
            base = os.path.splitext(path)[0]  # 확장자 제거
            self.var_output.set(f"{base}_결과.xlsx")


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _browse_output — 결과 저장 위치 선택 다이얼로그
    # ─────────────────────────────────────────────────────────────────
    def _browse_output(self):
        """
        파일 저장 다이얼로그를 열어 결과 엑셀 저장 경로를 선택하는 함수
        """
        path = filedialog.asksaveasfilename(
            title="결과 저장 위치",
            defaultextension=".xlsx",  # 확장자 미입력 시 자동으로 .xlsx 추가
            filetypes=[("Excel 파일", "*.xlsx")]
        )
        if path:
            self.var_output.set(path)


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _log — 로그 창에 메시지 출력
    # ─────────────────────────────────────────────────────────────────
    def _log(self, msg: str):
        """
        로그 창에 타임스탬프와 함께 메시지를 추가하는 함수

        주의: 이 함수는 별도 스레드에서도 호출됨
              tkinter는 메인 스레드에서만 UI 수정 가능하므로
              self.after(0, 함수)를 사용해 메인 스레드에 작업을 위임함
        """
        def _write():
            # 로그 창 편집 활성화 (평소엔 disabled 상태)
            self.log_text.configure(state="normal")
            # 현재 시간 포맷 (예: 15:23:45)
            ts = datetime.now().strftime("%H:%M:%S")
            # 텍스트 창 맨 끝에 새 줄 추가
            self.log_text.insert("end", f"[{ts}] {msg}\n")
            # 스크롤을 항상 최신 로그가 보이도록 맨 아래로 이동
            self.log_text.see("end")
            # 다시 편집 불가 상태로 변경
            self.log_text.configure(state="disabled")

        # after(0, 함수): 메인 이벤트 루프에 함수 실행을 예약 (0ms 후 = 즉시)
        # 스레드에서 직접 UI 수정하면 충돌하므로 이 방식으로 안전하게 처리
        self.after(0, _write)


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _update_progress — 진행률 바 및 텍스트 업데이트
    # ─────────────────────────────────────────────────────────────────
    def _update_progress(self, current, total):
        """
        진행률 바와 진행 상태 텍스트를 업데이트하는 함수
        automation.py의 run_automation()에서 고객 1명 처리 완료 시 호출됨

        매개변수:
            current (int): 현재까지 처리한 고객 수
            total   (int): 전체 고객 수
        """
        def _update():
            # 퍼센트 계산 (정수로 변환)
            pct = int(current / total * 100)
            # 프로그레스바 값 설정 (0~100)
            self.progress["value"] = pct
            self.var_progress_label.set(
                f"{current} / {total} 명 처리 중... ({pct}%)")

        self.after(0, _update)  # 메인 스레드에서 안전하게 UI 업데이트


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _start — 조회 시작 버튼 클릭 시 실행
    # ─────────────────────────────────────────────────────────────────
    def _start(self):
        """
        조회 시작 버튼 클릭 시 실행되는 함수

        역할:
          1. 입력값 유효성 검사
          2. UI 상태 변경 (시작 버튼 비활성화, 중단 버튼 활성화)
          3. automation.py의 run_automation()을 별도 스레드로 실행
             (별도 스레드로 실행하지 않으면 조회 중 GUI가 완전히 멈춤)
        """

        # 입력창에서 값 가져오기
        # .get(): 입력창의 현재 텍스트 반환
        # .strip(): 앞뒤 공백 제거
        uid      = self.entry_id.get().strip()
        pw       = self.entry_pw.get().strip()
        excel    = self.var_excel.get().strip()
        out      = self.var_output.get().strip()
        col_id   = self.entry_col_id.get().strip()
        col_name = self.entry_col_name.get().strip()

        # ── 입력값 유효성 검사 ────────────────────────────────────────
        if not uid or not pw:
            # messagebox.showwarning: 경고 팝업 표시 후 함수 종료
            messagebox.showwarning("입력 오류", "아이디와 비밀번호를 입력해주세요.")
            return  # 여기서 함수 종료 (이후 코드 실행 안 함)

        if not excel or not os.path.exists(excel):
            # os.path.exists: 파일이 실제로 존재하는지 확인
            messagebox.showwarning("입력 오류", "고객 엑셀 파일을 선택해주세요.")
            return

        if not out:
            messagebox.showwarning("입력 오류", "저장 위치를 선택해주세요.")
            return

        # ── UI 상태 변경 ──────────────────────────────────────────────
        self._stop_flag = False   # 중단 플래그 초기화
        self._running   = True    # 실행 중 상태로 변경

        # 조회 중 다시 시작 버튼 못 누르게 비활성화
        self.btn_start.configure(state="disabled")
        # 중단 버튼 활성화
        self.btn_stop.configure(state="normal")
        # 프로그레스바 초기화
        self.progress["value"] = 0
        self.var_progress_label.set("시작 중...")

        # ── 별도 스레드에서 자동화 실행 ──────────────────────────────
        def _run():
            """
            별도 스레드에서 실행되는 내부 함수
            run_automation() 호출 및 완료/오류 처리
            """
            try:
                # 핵심: automation.py의 전체 자동화 실행
                run_automation(
                    user_id=uid,
                    password=pw,
                    excel_path=excel,
                    col_id=col_id,
                    col_name=col_name,
                    output_path=out,
                    log_fn=self._log,                        # 로그 출력 함수 전달
                    progress_fn=self._update_progress,       # 진행률 업데이트 함수 전달
                    stop_flag=lambda: self._stop_flag,       # 중단 여부 확인 함수 전달
                    # lambda: self._stop_flag → 호출할 때마다 현재 _stop_flag 값 반환
                )

                # 중단 없이 정상 완료된 경우
                if not self._stop_flag:
                    # after()로 메인 스레드에서 UI 업데이트
                    self.after(0, lambda: self.var_progress_label.set("✅ 완료!"))
                    self.after(0, lambda: messagebox.showinfo(
                        "완료", f"조회가 완료되었습니다!\n\n저장 위치:\n{out}"
                    ))

            except Exception as e:
                # 예상치 못한 오류 발생 시 로그에 출력하고 오류 팝업 표시
                self._log(f"오류 발생: {e}")
                self.after(0, lambda: messagebox.showerror(
                    "오류 발생", f"오류가 발생했습니다:\n\n{e}"
                ))

            finally:
                # 정상/오류/중단 어떤 경우에도 버튼 상태 복구
                self._running = False
                self.after(0, lambda: self.btn_start.configure(state="normal"))
                self.after(0, lambda: self.btn_stop.configure(state="disabled"))

        # threading.Thread: 새로운 스레드(실행 흐름) 생성
        # target=_run: 스레드에서 실행할 함수
        # daemon=True: 메인 창이 닫히면 이 스레드도 자동 종료
        threading.Thread(target=_run, daemon=True).start()


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _stop — 중단 버튼 클릭 시 실행
    # ─────────────────────────────────────────────────────────────────
    def _stop(self):
        """
        중단 버튼 클릭 시 실행되는 함수
        즉시 멈추지 않고 현재 처리 중인 고객이 완료된 후 멈춤
        (_stop_flag를 True로 설정 → run_automation()의 루프에서 감지)
        """
        if self._running:
            self._stop_flag = True  # 중단 플래그 설정
            self._log("중단 요청... 현재 고객 완료 후 멈춥니다.")
            self.btn_stop.configure(state="disabled")  # 중단 버튼 다시 비활성화


    # ─────────────────────────────────────────────────────────────────
    # [메서드] _on_close — 창 닫기(X 버튼) 처리
    # ─────────────────────────────────────────────────────────────────
    def _on_close(self):
        """
        창의 X 버튼을 클릭할 때 실행되는 함수
        조회 중에 창을 닫으면 중단 플래그를 설정하고 종료
        (중단 플래그 없이 그냥 닫으면 브라우저가 백그라운드에 남을 수 있음)
        """
        if self._running:
            self._stop_flag = True  # 실행 중이면 중단 신호 보내기
        self.destroy()  # 창 완전히 닫기


# ══════════════════════════════════════════════════════════════════════════
# 프로그램 진입점
# - if __name__ == "__main__": 이 파일을 직접 실행할 때만 아래 코드 실행
#   (다른 파일에서 import할 때는 실행되지 않음)
# ══════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = App()    # App 클래스 인스턴스 생성 (창 표시)
    app.mainloop() # tkinter 이벤트 루프 시작 (창이 닫힐 때까지 실행 유지)
