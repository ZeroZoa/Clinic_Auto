"""
automation.py
=============
GC Labs 검사결과 자동 조회 - 핵심 로직 파일

이 파일이 하는 일:
  1. 엑셀 파일(yyyymmdd.xlsx)의 파일명에서 날짜를 읽고, 고객 목록(차트번호/수신자명)을 읽는다
  2. Chrome 브라우저를 자동으로 열어 GC Labs 사이트에 로그인한다
  3. 로그인 직후 뜨는 크롬 보안 팝업을 pyautogui로 닫는다
  4. 각 고객의 차트번호와 날짜로 검사결과를 조회한다
     - 날짜: 파일명 날짜(시작일) ~ 파일명 날짜 +2일(종료일)
     - 차트번호: 엑셀의 차트번호 컬럼값
  5. 조회 결과에서 8개 지정 항목(FSH/LH/E2/Tes/DHEA-S/IGF-1/HbA1c/vitD)만 추출한다
  6. 추출한 결과를 엑셀 한 셀에 저장한다 (없는 항목은 X 표시)

GUI(main.py)에서 run_automation() 함수를 호출하는 방식으로 사용됨
"""

# ── 파이썬 기본 내장 라이브러리 ──────────────────────────────────────────
import re       # 정규표현식: 문자열에서 특정 패턴을 찾거나 제거할 때 사용
                # 사용처: 검사명에서 【H105】 같은 검사코드 제거
import time     # 시간 지연: 페이지 로딩 완료를 기다릴 때 사용
import os       # 파일 경로 처리: 파일명에서 확장자 제거 등
import pyautogui  # OS 레벨 키보드/마우스 제어: 크롬 보안 팝업(HTML 접근 불가) 닫기용
from datetime import datetime, timedelta
# datetime : 문자열 ↔ 날짜 객체 변환
# timedelta: 날짜 간격 계산 (예: +2일 / 달·년도 경계도 자동 처리)

# ── 외부 설치 라이브러리 ─────────────────────────────────────────────────
import pandas as pd        # 엑셀 읽기/쓰기 및 표 형태 데이터 처리
from bs4 import BeautifulSoup  # HTML 파싱: 검사결과 테이블에서 데이터 추출

# ── Selenium: 브라우저 자동화 라이브러리 ────────────────────────────────
from selenium import webdriver
# Chrome 브라우저를 파이썬 코드로 제어하는 핵심 객체

from selenium.webdriver.common.by import By
# HTML 요소를 찾는 방식 지정 (CSS 셀렉터, ID, XPath 등)
# 사용처: By.CSS_SELECTOR → "#userid" 같은 CSS 셀렉터로 요소 찾기

from selenium.webdriver.support.ui import WebDriverWait
# 특정 요소가 나타날 때까지 최대 N초 기다리는 기능
# time.sleep과 달리 조건이 충족되면 즉시 통과 → 불필요한 대기 없음

from selenium.webdriver.support import expected_conditions as EC
# WebDriverWait과 함께 사용하는 대기 조건 모음
# 사용처: EC.presence_of_element_located → 요소가 DOM에 존재할 때까지 대기

from selenium.webdriver.chrome.service import Service
# ChromeDriver 실행 서비스 관리

from webdriver_manager.chrome import ChromeDriverManager
# 현재 설치된 Chrome 버전에 맞는 ChromeDriver를 자동으로 다운로드/설치
# → 드라이버 버전 불일치 오류 방지

from selenium.webdriver.common.action_chains import ActionChains
# 실제 마우스 이동·클릭을 시뮬레이션하는 객체
# 사용처: JS click()으로는 사이트 이벤트 핸들러가 작동 안 할 때 사용


# ══════════════════════════════════════════════════════════════════════════
# 사이트 URL 상수
# - 상수(constant): 변하지 않는 고정값. 대문자로 작성하는 것이 파이썬 관례
# ══════════════════════════════════════════════════════════════════════════
URL_LOGIN = "https://www.gclabs.co.kr/"
# 로그인 전 접속 주소 (도메인: gclabs.co.kr)

URL_MAIN  = "https://www.gclabs.net/Shared/Main"
# 로그인 성공 후 이동되는 검사결과 조회 페이지
# 로그인 후 도메인이 gclabs.co.kr → gclabs.net 으로 바뀜


# ══════════════════════════════════════════════════════════════════════════
# CSS 셀렉터 상수
# - CSS 셀렉터: HTML 요소를 선택하는 문법
#   #userid        → id="userid" 인 요소
#   button.btn-green → class="btn-green" 인 button 요소
# - 아래 값들은 F12 개발자도구로 실제 사이트 HTML을 확인해서 작성함
# ══════════════════════════════════════════════════════════════════════════

# 로그인 페이지 요소
SEL_ID_INPUT  = "#userid"               # 아이디 입력창
SEL_PW_INPUT  = "#passwd"               # 비밀번호 입력창
SEL_LOGIN_BTN = "button.btn.btn-green"  # 로그인 버튼

# 검사결과 조회 페이지 - 검색 조건 입력 요소
SEL_DATE_RADIO = "#requestDateRadios2"  # '기간' 라디오 버튼 (전체 vs 기간 중 기간 선택)
SEL_DATE_START = "#reqDaStart"          # 의뢰기간 시작일 입력창 (jQuery datepicker)
SEL_DATE_END   = "#reqDaEnd"            # 의뢰기간 종료일 입력창 (jQuery datepicker)
SEL_REG_INPUT  = "#inputChatNo"         # 등록번호(=차트번호) 입력창
SEL_SEARCH_BTN = "#btn_search"          # 조회 버튼

# 검사결과 조회 페이지 - 결과 표시 요소
SEL_LIST_TABLE  = "#leftGridReqNo"    # 조회 후 왼쪽에 표시되는 의뢰 목록 테이블
SEL_RESULT_BODY = "#testResultList1"  # 목록에서 행 클릭 시 오른쪽에 표시되는 검사결과 tbody


# ══════════════════════════════════════════════════════════════════════════
# 검사항목 매핑 테이블
# - key  : 웹 사이트에 표시되는 검사명 (정확히 일치해야 함 / 대소문자·괄호 포함)
# - value: 결과 엑셀에 저장할 컬럼명
# - 이 8개 항목만 수집하고 나머지 항목은 무시함
# ══════════════════════════════════════════════════════════════════════════
TEST_NAME_MAP = {
    "FSH":                  "FSH",    # 웹 표기와 동일
    "LH":                   "LH",     # 웹 표기와 동일
    "Estradiol(E2)":        "E2",     # 웹: Estradiol(E2)        → 엑셀: E2
    "Testosterone":         "Tes",    # 웹: Testosterone         → 엑셀: Tes
    "DHEA-S [ECLIA]":       "DHEA-S", # 웹: DHEA-S [ECLIA]       → 엑셀: DHEA-S
    "Somatomedin-C(IGF-1)": "IGF-1",  # 웹: Somatomedin-C(IGF-1) → 엑셀: IGF-1
    "HbA1c":                "HbA1c",  # 웹 표기와 동일
    "25-(OH) Vitamin D":    "vitD",   # 웹: 25-(OH) Vitamin D    → 엑셀: vitD
}


# ══════════════════════════════════════════════════════════════════════════
# [함수 1] setup_driver — Chrome 브라우저 초기 설정 및 실행
# ══════════════════════════════════════════════════════════════════════════
def setup_driver(headless: bool = False) -> webdriver.Chrome:
    """
    Selenium용 Chrome 브라우저를 설정하고 실행하는 함수

    매개변수:
        headless (bool): True  → 브라우저 창을 숨기고 백그라운드 실행
                         False → 브라우저 창이 화면에 보이게 실행 (기본값)

    반환값:
        webdriver.Chrome: 이후 코드에서 제어할 Chrome 브라우저 객체
    """
    # ChromeOptions: 브라우저 실행 전 옵션을 설정하는 객체
    options = webdriver.ChromeOptions()

    if headless:
        options.add_argument("--headless=new")  # 창 없이 백그라운드 실행

    options.add_argument("--no-sandbox")
    # 리눅스/도커 환경에서 Chrome이 root 권한으로 실행될 때 필요한 옵션
    # Windows에서는 효과 없지만 있어도 무방

    options.add_argument("--disable-dev-shm-usage")
    # /dev/shm 공유 메모리 부족으로 인한 크래시 방지 옵션

    options.add_argument("--window-size=1400,900")
    # 브라우저 창 초기 크기 (너무 작으면 요소가 뷰포트 밖으로 나가 클릭 실패할 수 있음)

    # ChromeDriverManager().install()
    # → 현재 PC에 설치된 Chrome 버전을 감지해 맞는 ChromeDriver를 자동 다운로드
    # → 드라이버를 수동으로 관리할 필요 없음
    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options
    )

    # implicitly_wait(10): find_element 호출 시 요소가 없으면 최대 10초 자동 재시도
    # 페이지 로딩 중 요소가 아직 없을 때 즉시 오류를 내지 않고 대기
    driver.implicitly_wait(10)

    return driver


# ══════════════════════════════════════════════════════════════════════════
# [함수 2] login — GC Labs 사이트 로그인
# ══════════════════════════════════════════════════════════════════════════
def login(driver: webdriver.Chrome, user_id: str, password: str, log_fn=print):
    """
    GC Labs 로그인 페이지에서 아이디/비밀번호를 입력하고 로그인하는 함수
    로그인 성공 시 gclabs.net 도메인으로 자동 이동됨

    매개변수:
        driver   : setup_driver()로 생성한 Chrome 브라우저 객체
        user_id  : GC Labs 로그인 아이디
        password : GC Labs 로그인 비밀번호
        log_fn   : 로그 출력 함수
                   기본값은 print (터미널 출력)
                   GUI 실행 시 화면 로그창 출력 함수로 교체됨
    """
    log_fn("로그인 중...")
    driver.get(URL_LOGIN)  # 로그인 페이지로 이동

    wait = WebDriverWait(driver, 15)
    # 아이디 입력창이 나타날 때까지 최대 15초 대기 (페이지 로딩 완료 확인)
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_ID_INPUT)))

    # 아이디 / 비밀번호 입력
    driver.find_element(By.CSS_SELECTOR, SEL_ID_INPUT).send_keys(user_id)
    driver.find_element(By.CSS_SELECTOR, SEL_PW_INPUT).send_keys(password)

    # 로그인 버튼 클릭
    # 주의: 사이트 배너/팝업 이미지가 버튼을 가릴 수 있어 일반 .click() 실패 가능
    # → JS로 직접 click() 이벤트를 발생시켜 가림 여부와 무관하게 클릭
    login_btn = driver.find_element(By.CSS_SELECTOR, SEL_LOGIN_BTN)
    driver.execute_script("arguments[0].click();", login_btn)
    # arguments[0]: execute_script에 전달한 첫 번째 파이썬 변수(login_btn)를 JS에서 참조

    # 로그인 성공 판단: URL에 "gclabs.net"이 포함될 때까지 대기
    wait.until(EC.url_contains("gclabs.net"))
    log_fn("로그인 완료 ✅")


# ══════════════════════════════════════════════════════════════════════════
# [함수 3] read_input_excel — 고객 목록 엑셀 읽기 + 날짜 파싱
# ══════════════════════════════════════════════════════════════════════════
def read_input_excel(path: str, col_id: str, col_name: str):
    """
    고객 목록 엑셀 파일을 읽어 조회 날짜와 고객 DataFrame을 반환하는 함수

    파일명 규칙: yyyymmdd.xlsx (예: 20260509.xlsx)
    → 파일 내부에 날짜 셀이 없어도 파일명에서 자동 파싱

    엑셀 내부 구조:
        1행 : 헤더 (차트번호, 수신자명, ...)
        2행~ : 실제 데이터 (55598, 홍길동, ...)

    매개변수:
        path     : 엑셀 파일 전체 경로 (예: C:/Users/.../20260509.xlsx)
        col_id   : 차트번호 컬럼명 (GUI 입력값, 예: "차트번호")
        col_name : 수신자명 컬럼명 (GUI 입력값, 예: "수신자명")

    반환값:
        search_date  (str)       : "2026-05-09" 형식 날짜 문자열 (조회 시작일)
        df_customers (DataFrame) : 고객 목록 (차트번호 5자리 정규화 완료)
    """
    # 파일 전체 경로에서 파일명만 추출 후 확장자 제거
    # 예) "C:/Users/.../20260509.xlsx" → "20260509"
    filename = os.path.splitext(os.path.basename(path))[0]

    try:
        # 파일명 "20260509" → 날짜 객체 → "2026-05-09" 문자열 변환
        # format="%Y%m%d": %Y=4자리연도, %m=2자리월, %d=2자리일
        search_date = pd.to_datetime(filename, format="%Y%m%d").strftime("%Y-%m-%d")
    except ValueError:
        raise ValueError(f"파일명이 yyyymmdd 형식이 아닙니다: {filename}")

    # 엑셀 읽기
    # header=0     : 첫 번째 행을 컬럼명으로 사용
    # dtype={...}  : 차트번호 컬럼을 문자열로 강제 읽기
    #                (숫자로 읽으면 앞자리 0 소실 예: 01234 → 1234)
    df = pd.read_excel(path, header=0, dtype={col_id: str})

    # 컬럼명 불일치 검사: GUI 입력값과 실제 엑셀 헤더가 다를 경우 안내
    if col_id not in df.columns:
        raise ValueError(
            f"엑셀에서 '{col_id}' 컬럼을 찾을 수 없습니다.\n"
            f"실제 컬럼명: {list(df.columns)}\n"
            f"GUI의 '차트번호 컬럼' 값을 실제 컬럼명으로 수정해주세요."
        )
    if col_name not in df.columns:
        raise ValueError(
            f"엑셀에서 '{col_name}' 컬럼을 찾을 수 없습니다.\n"
            f"실제 컬럼명: {list(df.columns)}\n"
            f"GUI의 '이름 컬럼' 값을 실제 컬럼명으로 수정해주세요."
        )

    # 차트번호 5자리 정규화
    # .astype(str) : 숫자형으로 읽혔을 경우 문자열로 변환
    # .str.strip()  : 앞뒤 공백 제거
    # .str.zfill(5) : 5자리 미만이면 앞에 '0' 채움 (예: "123" → "00123")
    df[col_id] = df[col_id].astype(str).str.strip().str.zfill(5)

    return search_date, df


# ══════════════════════════════════════════════════════════════════════════
# [함수 4] parse_result_table — 검사결과 HTML 파싱
# ══════════════════════════════════════════════════════════════════════════
def parse_result_table(html: str) -> list[dict]:
    """
    검사결과 테이블의 HTML 소스에서 TEST_NAME_MAP에 정의된 8개 항목만 추출

    GC Labs 결과 테이블 구조 (tbody#testResultList1):
        <tr class="rowColor2">
            <td>보험코드</td>
            <td class="openDetail">검사명 【코드】</td>   ← tds[1]
            <td>결과값</td>                               ← tds[2]  (이상치면 <font>로 감쌈)
            <td>판정(H/L)</td>                            ← 미사용
            ...
        </tr>

    건너뛰는 행:
        upTstcdBorder 클래스가 있는 행
        → "DIFF Count", "Urine Routine" 같은 그룹 제목 행 (결과값 없음)

    매개변수:
        html (str): SEL_RESULT_BODY(#testResultList1)의 outerHTML 문자열

    반환값:
        list[dict]: [{"검사명": 엑셀컬럼명, "결과": 결과값}, ...]
        예) [{"검사명": "FSH", "결과": "7.3"}, {"검사명": "HbA1c", "결과": "NGSP: 5.6"}]
    """
    soup = BeautifulSoup(html, "html.parser")
    rows = soup.select("tr.rowColor2")  # 결과 데이터 행만 선택
    results = []

    for tr in rows:
        # recursive=False: 직계 자식 td만 선택 (중첩 td 무시)
        tds = tr.find_all("td", recursive=False)
        if len(tds) < 3:
            continue  # td가 3개 미만이면 불완전한 행 → 스킵

        # 그룹 제목 행 스킵 (검사명 td에 upTstcdBorder 클래스가 있는 경우)
        name_td = tds[1]
        if "upTstcdBorder" in name_td.get("class", []):
            continue

        # 검사명 추출: 【H105】 같은 검사코드 제거
        # get_text(separator=" "): 태그 안 텍스트를 공백으로 이어붙임
        raw_name  = name_td.get_text(separator=" ", strip=True)
        test_name = re.sub(r"【.*?】", "", raw_name).strip()
        # re.sub(패턴, 대체문자, 대상문자열)
        # r"【.*?】": 【로 시작해서 】로 끝나는 최소 매칭 문자열 제거

        # TEST_NAME_MAP에 없는 항목은 무시 (8개만 수집)
        if test_name not in TEST_NAME_MAP:
            continue

        # 결과값 추출
        # HbA1c처럼 결과가 여러 줄인 경우: "NGSP: 5.6\nIFCC: 38\n..."
        # → 첫 줄만 사용: split("\n")[0] → "NGSP: 5.6"
        # strip=False: 줄바꿈 문자를 유지한 채 텍스트 추출 (split 후 strip으로 공백 정리)
        result_val = tds[2].get_text(strip=False).split("\n")[0].strip()

        results.append({
            "검사명": TEST_NAME_MAP[test_name],  # 웹 검사명 → 엑셀 컬럼명으로 변환 저장
            "결과":   result_val,
        })

    return results


# ══════════════════════════════════════════════════════════════════════════
# [함수 5] search_patient — 단일 고객 검사결과 조회
# ══════════════════════════════════════════════════════════════════════════
def search_patient(
    driver: webdriver.Chrome,
    search_date: str,
    end_date: str,
    patient_id: str,
    log_fn=print,
) -> list[dict]:
    """
    날짜 범위 + 차트번호로 한 명의 검사결과를 조회하는 함수

    조회 흐름:
        1. 기간 라디오 버튼 선택
        2. 시작일/종료일 입력 (jQuery datepicker → JS 이벤트로 강제 적용)
        3. 차트번호 입력
        4. 조회 버튼 클릭 → 목록 로딩 대기
        5. 목록 첫 번째 행 클릭 → 결과 패널이 새 데이터로 바뀔 때까지 대기
        6. 결과 테이블 HTML 파싱

    날짜 + 차트번호 조합으로 결과가 1건으로 특정되므로
    목록의 첫 번째 행만 클릭하면 됨

    매개변수:
        driver      : Chrome 브라우저 객체
        search_date : 조회 시작일 "2026-05-09" 형식 (파일명에서 파싱)
        end_date    : 조회 종료일 "2026-05-11" 형식 (시작일 +2일, run_automation에서 계산)
        patient_id  : 차트번호 5자리 문자열 (예: "55598")
        log_fn      : 로그 출력 함수

    반환값:
        list[dict]: [{"검사명": "FSH", "결과": "7.3"}, ...] 검사항목 리스트
        결과 없으면 빈 리스트 [] 반환
    """
    wait = WebDriverWait(driver, 15)
    # 조회 페이지가 준비됐는지 확인: 등록번호 입력창이 나타날 때까지 대기
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_REG_INPUT)))

    # ── 1. 기간 라디오 버튼 선택 ─────────────────────────────────────
    radio = driver.find_element(By.CSS_SELECTOR, SEL_DATE_RADIO)
    if not radio.is_selected():
        # is_selected(): 이미 선택된 경우 재클릭 방지
        driver.execute_script("arguments[0].click();", radio)
        time.sleep(0.3)  # 라디오 클릭 후 날짜 입력창이 활성화될 때까지 대기

    # ── 2. 날짜 입력 ─────────────────────────────────────────────────
    # 날짜 입력창이 jQuery datepicker 방식이라 단순 value 설정으로는 적용 안 됨
    # → JS로 value 설정 후 change/blur/input 이벤트를 강제 발생시켜 datepicker에 인식시킴
    driver.execute_script("""
        var start = document.querySelector(arguments[0]);
        var end   = document.querySelector(arguments[1]);
        start.value = arguments[2];
        end.value   = arguments[3];
        ['change', 'blur', 'input'].forEach(function(evt) {
            start.dispatchEvent(new Event(evt, { bubbles: true }));
            end.dispatchEvent(new Event(evt, { bubbles: true }));
        });
    """, SEL_DATE_START, SEL_DATE_END, search_date, end_date)
    # arguments[0]: 시작일 셀렉터  arguments[1]: 종료일 셀렉터
    # arguments[2]: 시작일 값      arguments[3]: 종료일 값
    time.sleep(0.2)  # 이벤트 처리 완료 대기

    # ── 3. 차트번호 입력 ─────────────────────────────────────────────
    reg_input = driver.find_element(By.CSS_SELECTOR, SEL_REG_INPUT)
    reg_input.clear()               # 이전 고객 차트번호 삭제
    reg_input.send_keys(patient_id)  # 새 차트번호 입력

    # ── 4. 조회 버튼 클릭 → 목록 로딩 대기 ──────────────────────────
    driver.find_element(By.CSS_SELECTOR, SEL_SEARCH_BTN).click()

    # 목록 테이블에 실제 데이터 행(tr.even 또는 tr.odd)이 나타날 때까지 최대 15초 대기
    # tr.even/tr.odd: 실제 데이터 행 / reqDtRow(날짜 구분행)는 제외
    try:
        wait.until(EC.presence_of_element_located((
            By.CSS_SELECTOR,
            f"{SEL_LIST_TABLE} tbody tr.even, {SEL_LIST_TABLE} tbody tr.odd"
        )))
    except Exception:
        log_fn("  ⚠ 조회 결과 없음")
        return []

    time.sleep(0.3)  # 목록 행 전체 렌더링 완료 대기

    # ── 5. 목록 첫 번째 행 클릭 → 결과 패널 업데이트 대기 ────────────
    first_row = driver.find_element(
        By.CSS_SELECTOR,
        f"{SEL_LIST_TABLE} tbody tr.even, {SEL_LIST_TABLE} tbody tr.odd"
    )

    # 클릭 전 현재 결과 패널 HTML 저장
    # → 클릭 후 패널이 바뀌었는지 비교할 기준값으로 사용
    # → 이전 환자 데이터를 현재 환자 결과로 오인하는 문제 방지
    try:
        old_html = driver.find_element(
            By.CSS_SELECTOR, SEL_RESULT_BODY
        ).get_attribute("outerHTML")
    except Exception:
        old_html = ""

    # 행을 화면 중앙으로 스크롤: 테이블 헤더가 행을 가리면 클릭 실패하므로 중앙 정렬
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", first_row)
    time.sleep(0.3)  # 스크롤 완료 대기

    # ActionChains로 실제 마우스 클릭 시뮬레이션
    # JS click()은 사이트의 클릭 이벤트 핸들러를 트리거하지 못하는 경우가 있어
    # ActionChains(실제 마우스 동작)를 사용
    ActionChains(driver).move_to_element(first_row).click().perform()

    # 결과 패널이 새 데이터로 교체될 때까지 최대 10초 polling
    # 조건: HTML이 이전과 달라졌고 && 결과 행(rowColor2)이 존재함
    deadline = time.time() + 10
    while time.time() < deadline:
        try:
            new_html = driver.find_element(
                By.CSS_SELECTOR, SEL_RESULT_BODY
            ).get_attribute("outerHTML")
            if new_html != old_html and "rowColor2" in new_html:
                break  # 새 데이터로 교체 완료 → 루프 탈출
        except Exception:
            pass
        time.sleep(0.3)  # 0.3초마다 재확인
    else:
        # while 루프가 break 없이 끝난 경우 (10초 초과)
        log_fn("  ⚠ 검사결과 패널 업데이트 대기 시간 초과")
        return []

    time.sleep(0.3)  # 결과 테이블 전체 렌더링 완료 대기

    # ── 6. 결과 테이블 HTML 파싱 ─────────────────────────────────────
    tbody_html = driver.find_element(
        By.CSS_SELECTOR, SEL_RESULT_BODY
    ).get_attribute("outerHTML")
    # outerHTML: 해당 요소 자신을 포함한 전체 HTML 문자열

    parsed = parse_result_table(tbody_html)
    log_fn(f"  {len(parsed)}개 항목 수집")
    return parsed


# ══════════════════════════════════════════════════════════════════════════
# [함수 6] flatten_patient — 검사항목 리스트 → 엑셀 1셀 텍스트 변환
# ══════════════════════════════════════════════════════════════════════════
def flatten_patient(items: list[dict]) -> dict:
    """
    search_patient()가 반환한 검사항목 리스트를 엑셀 한 셀에 저장할 텍스트로 변환

    변환 규칙:
        - TEST_NAME_MAP 순서대로 8개 항목을 출력
        - 조회된 항목: "FSH: 7.3" 형태로 표시
        - 조회 안 된 항목: "E2: X" 형태로 표시

    출력 예시 (한 셀 안에 줄바꿈으로 구분):
        FSH: 7.3
        LH: 5.8
        E2: X
        Tes: 9.91
        DHEA-S: 65.3
        IGF-1: 137.0
        HbA1c: NGSP: 5.6
        vitD: 66.7

    매개변수:
        items (list[dict]): search_patient()의 반환값

    반환값:
        {"검사결과": "FSH: 7.3\nLH: 5.8\n..."} 형태의 딕셔너리
        → run_automation에서 차트번호/수신자명과 합쳐져 최종 엑셀 행이 됨
    """
    # 8개 항목 전부 "X"로 초기화
    # dict comprehension: {key: value for key in iterable}
    # TEST_NAME_MAP.values() = ["FSH", "LH", "E2", "Tes", "DHEA-S", "IGF-1", "HbA1c", "vitD"]
    collected = {col: "X" for col in TEST_NAME_MAP.values()}

    # 조회된 항목의 결과값으로 "X" 덮어쓰기
    for item in items:
        col_name = item["검사명"]  # parse_result_table에서 이미 TEST_NAME_MAP 컬럼명으로 변환됨
        if col_name in collected:
            collected[col_name] = item["결과"]

    # {"FSH": "7.3", "LH": "5.8", ...} → ["FSH: 7.3", "LH: 5.8", ...] → 줄바꿈으로 연결
    lines = [f"{name}: {val}" for name, val in collected.items()]
    return {"검사결과": "\n".join(lines)}


# ══════════════════════════════════════════════════════════════════════════
# [함수 7] run_automation — 전체 자동화 실행 (GUI에서 호출하는 진입점)
# ══════════════════════════════════════════════════════════════════════════
def run_automation(
    user_id: str,
    password: str,
    excel_path: str,
    col_id: str,
    col_name: str,
    output_path: str,
    log_fn=print,
    progress_fn=None,
    stop_flag=None,
):
    """
    전체 자동화 프로세스를 순서대로 실행하는 함수
    main.py의 _start()에서 별도 스레드로 호출됨 (GUI 멈춤 방지)

    실행 순서:
        [1/4] 엑셀 읽기     → 조회 날짜(시작일/종료일) + 고객 목록 추출
        [2/4] 로그인        → 브라우저 실행 → 로그인 → 크롬 팝업 닫기 → 조회 페이지 이동
        [3/4] 고객별 조회   → 차트번호로 검사결과 조회 → 결과 수집
        [4/4] 엑셀 저장     → 수집한 결과를 엑셀 파일로 저장

    날짜 계산:
        - 시작일: 파일명에서 파싱한 날짜 (예: 20260509 → "2026-05-09")
        - 종료일: 시작일 + 2일 (예: "2026-05-11")
        - 날짜 계산은 여기서 1회만 수행하고 search_patient에 인자로 전달
          (매 고객마다 반복 계산하는 낭비 제거)

    매개변수:
        user_id     : GC Labs 로그인 아이디
        password    : GC Labs 로그인 비밀번호
        excel_path  : 고객 목록 엑셀 경로 (yyyymmdd.xlsx 형식)
        col_id      : 차트번호 컬럼명
        col_name    : 수신자명 컬럼명
        output_path : 결과 저장 엑셀 경로
        log_fn      : 로그 출력 함수 (GUI 화면에 실시간 표시)
        progress_fn : 진행률 업데이트 함수 (progress_fn(현재순번, 전체수) 형태로 호출)
                      None이면 진행률 업데이트 안 함
        stop_flag   : 중단 여부 확인 함수 (stop_flag() → True면 중단)
                      None이면 중단 기능 없음

    반환값:
        output_path (str): 저장 완료된 결과 파일 경로
    """
    log_fn("=" * 45)
    log_fn("  GC Labs 자동 조회 시작")
    log_fn("=" * 45)

    # ── [1/4] 엑셀 읽기 ──────────────────────────────────────────────
    log_fn("\n[1/4] 엑셀 파일 읽는 중...")
    search_date, df_customers = read_input_excel(excel_path, col_id, col_name)
    total = len(df_customers)

    # 날짜 계산: 여기서 1회만 수행 → search_patient에 인자로 전달
    # timedelta(days=2): 달·년도 경계(예: 12/30 → 1/1)도 자동 처리
    end_date = (
        datetime.strptime(search_date, "%Y-%m-%d") + timedelta(days=4)
    ).strftime("%Y-%m-%d")

    log_fn(f"  조회 기간: {search_date} ~ {end_date}")
    log_fn(f"  총 {total}명")

    # ── [2/4] 브라우저 시작 & 로그인 ─────────────────────────────────
    log_fn("\n[2/4] 브라우저 시작...")
    driver = setup_driver(headless=False)
    all_flat = []  # 전체 고객 결과를 담을 리스트

    try:
        login(driver, user_id, password, log_fn)

        # 로그인 직후 크롬 보안 팝업 닫기
        # HTML에 접근 불가한 크롬 자체 팝업이므로 pyautogui로 OS 레벨 Enter 입력
        time.sleep(2)              # 팝업이 완전히 렌더링될 때까지 대기
        pyautogui.press('enter')   # 실제 Enter 키 입력으로 팝업 닫기
        time.sleep(0.5)            # 팝업 닫힘 완료 대기
        log_fn("팝업 닫음 ✅")

        # 조회 페이지로 이동 (최초 1회만 / 이후 고객 순회 시 페이지 재이동 없음)
        driver.get(URL_MAIN)
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, SEL_REG_INPUT))
        )

        # ── [3/4] 고객별 순회 조회 ───────────────────────────────────
        log_fn("\n[3/4] 고객별 조회 시작...")

        for i, (_, row) in enumerate(df_customers.iterrows()):
            # enumerate(): (순번, 값) 쌍으로 순회
            # iterrows(): DataFrame 각 행을 (인덱스, Series) 튜플로 반환
            # (_, row): 인덱스는 사용 안 하므로 _ 로 무시

            # 중단 버튼 확인: stop_flag()가 True면 루프 탈출
            if stop_flag and stop_flag():
                log_fn("\n⛔ 사용자 중단 요청")
                break

            pid  = str(row[col_id]).strip()
            name = str(row[col_name]).strip()
            log_fn(f"\n  [{i + 1}/{total}] {name} ({pid})")

            try:
                # 조회: 날짜 범위 + 차트번호로 검사결과 가져오기
                # end_date는 이미 위에서 계산된 값을 전달 (매번 재계산 불필요)
                items = search_patient(driver, search_date, end_date, pid, log_fn)

                # 8개 항목을 한 셀 텍스트로 정리
                flat = flatten_patient(items)
                flat[col_id]   = pid
                flat[col_name] = name

            except Exception as e:
                # 개별 고객 오류는 기록만 하고 다음 고객으로 계속 진행
                log_fn(f"  ❌ 오류: {e}")
                flat = {col_id: pid, col_name: name, "_오류": str(e)}

            all_flat.append(flat)

            # 진행률 업데이트 (GUI 프로그레스바 갱신)
            # → 결과 저장 직후 바로 업데이트해 직원이 진행 상황을 즉시 확인 가능
            if progress_fn:
                progress_fn(i + 1, total)

            # 다음 고객 조회 전 대기
            # 결과 패널이 완전히 초기화되기 전에 다음 조회가 시작되는 것을 방지
            time.sleep(1.5)

    finally:
        # 정상 완료 / 오류 / 중단 어느 경우에도 반드시 브라우저 종료
        driver.quit()

    # ── [4/4] 결과 엑셀 저장 ─────────────────────────────────────────
    log_fn("\n[4/4] 결과 저장 중...")

    # 딕셔너리 리스트 → DataFrame (표 형태)으로 변환
    df_results = pd.DataFrame(all_flat)

    # 차트번호, 수신자명을 맨 앞 컬럼으로 배치 (나머지는 그 뒤)
    front_cols = [col_id, col_name]
    other_cols = [c for c in df_results.columns if c not in front_cols]
    df_results = df_results[front_cols + other_cols]

    # 엑셀 파일 저장 (index=False: 행 번호 컬럼 제외)
    df_results.to_excel(output_path, index=False)

    log_fn(f"\n{'=' * 45}")
    log_fn(f"  ✅ 완료! 저장: {output_path}")
    log_fn(f"{'=' * 45}")

    return output_path
