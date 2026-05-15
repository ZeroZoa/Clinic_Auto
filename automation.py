"""
automation.py
=============
GC Labs 검사결과 자동 조회 - 핵심 로직 파일

이 파일이 하는 일:
  1. 엑셀 파일(yyyymmdd.xlsx)에서 날짜와 고객 목록을 읽는다
  2. Chrome 브라우저를 자동으로 열어 GC Labs 사이트에 로그인한다
  3. 각 고객의 차트번호로 검사결과를 조회한다
  4. 조회된 결과를 파싱(분석)해서 엑셀로 저장한다

GUI(main.py)에서 run_automation() 함수를 호출하는 방식으로 사용됨
"""

# ── 파이썬 기본 내장 라이브러리 ──────────────────────────────────────────
import re       # 정규표현식: 문자열에서 특정 패턴을 찾거나 제거할 때 사용 (예: 【H105】 같은 코드 제거)
import time     # 시간 지연(sleep): 페이지 로딩을 기다릴 때 사용
import os       # 파일 경로 처리: 파일명에서 확장자 제거 등
from datetime import datetime, timedelta
# datetime: 날짜/시간 객체 생성 및 계산
# timedelta: 날짜 간격 계산 (예: +2일, 달/년도 넘어가는 것도 자동 처리)

# ── 외부 설치 라이브러리 ─────────────────────────────────────────────────
import pandas as pd                          # 엑셀 읽기/쓰기 및 데이터 처리
from bs4 import BeautifulSoup                # HTML 파싱: 웹페이지 소스에서 데이터 추출

# ── Selenium: 브라우저 자동화 라이브러리 ────────────────────────────────
from selenium import webdriver                                        # Chrome 브라우저 제어
from selenium.webdriver.common.by import By                           # HTML 요소 찾는 방법 지정 (CSS, ID 등)
from selenium.webdriver.support.ui import WebDriverWait               # 특정 요소가 나타날 때까지 기다리는 기능
from selenium.webdriver.support import expected_conditions as EC      # 기다리는 조건 정의 (예: 요소가 나타날 때까지)
from selenium.webdriver.chrome.service import Service                 # ChromeDriver 실행 서비스
from webdriver_manager.chrome import ChromeDriverManager              # ChromeDriver 자동 설치/관리
from selenium.webdriver.common.action_chains import ActionChains      # 실제 마우스 동작 시뮬레이션 (클릭 인터셉트 우회용)


# ══════════════════════════════════════════════════════════════════════════
# 사이트 접속 URL 상수
# - 상수(constant): 변하지 않는 고정값. 대문자로 작성하는 것이 파이썬 관례
# ══════════════════════════════════════════════════════════════════════════
URL_LOGIN = "https://www.gclabs.co.kr/"          # 로그인 페이지 주소
URL_MAIN  = "https://www.gclabs.net/Shared/Main" # 로그인 후 이동되는 조회 페이지 주소
                                                  # (로그인 전 도메인: gclabs.co.kr
                                                  #  로그인 후 도메인: gclabs.net 으로 바뀜)

# ══════════════════════════════════════════════════════════════════════════
# CSS 셀렉터 상수
# - CSS 셀렉터: HTML 요소를 선택하는 문법
#   #userid       → id="userid" 인 요소
#   button.btn    → <button class="btn"> 인 요소
# - F12 개발자도구에서 확인한 실제 HTML 기반
# ══════════════════════════════════════════════════════════════════════════

# 로그인 페이지 요소
SEL_ID_INPUT  = "#userid"              # 아이디 입력창
SEL_PW_INPUT  = "#passwd"              # 비밀번호 입력창
SEL_LOGIN_BTN = "button.btn.btn-green" # 로그인 버튼

# 조회 페이지 - 검색 조건 요소
SEL_DATE_RADIO = "#requestDateRadios2" # '기간' 라디오 버튼 (전체/기간 중 기간 선택)
SEL_DATE_START = "#reqDaStart"         # 의뢰기간 시작일 입력창
SEL_DATE_END   = "#reqDaEnd"           # 의뢰기간 종료일 입력창
SEL_REG_INPUT  = "#inputChatNo"        # 등록번호(=차트번호) 입력창
SEL_SEARCH_BTN = "#btn_search"         # 조회 버튼

# 조회 결과 요소
SEL_LIST_TABLE  = "#leftGridReqNo"   # 검색 결과 목록 테이블 (환자별 의뢰 목록)
SEL_RESULT_BODY = "#testResultList1" # 선택한 의뢰의 검사결과 테이블 본문(tbody)

# ══════════════════════════════════════════════════════════════════════════
# 검사항목 매핑 테이블
# - 웹에 표시되는 검사명(key) → 엑셀 컬럼명(value) 으로 변환
# - 이 8개 항목만 수집하고 나머지는 무시
# - 웹 검사명을 정확히 입력해야 함 (대소문자, 괄호 포함)
# ══════════════════════════════════════════════════════════════════════════
TEST_NAME_MAP = {
    "FSH":                  "FSH",     # 그대로
    "LH":                   "LH",      # 그대로
    "Estradiol(E2)":        "E2",      # 웹: Estradiol(E2) → 엑셀: E2
    "Testosterone":         "Tes",     # 웹: Testosterone  → 엑셀: Tes
    "DHEA-S [ECLIA]":       "DHEA-S",  # 웹: DHEA-S [ECLIA] → 엑셀: DHEA-S
    "Somatomedin-C(IGF-1)": "IGF-1",   # 웹: Somatomedin-C(IGF-1) → 엑셀: IGF-1
    "HbA1c":                "HbA1c",   # 그대로
    "25-(OH) Vitamin D":    "vitD",    # 웹: 25-(OH) Vitamin D → 엑셀: vitD
}


# ══════════════════════════════════════════════════════════════════════════
# [함수 1] setup_driver — Chrome 브라우저 준비
# ══════════════════════════════════════════════════════════════════════════
def setup_driver(headless: bool = False) -> webdriver.Chrome:
    """
    Selenium용 Chrome 브라우저를 설정하고 실행하는 함수

    매개변수:
        headless (bool): True면 브라우저 창을 숨기고 백그라운드로 실행
                         False(기본값)면 브라우저 창이 화면에 보임

    반환값:
        webdriver.Chrome: 제어 가능한 Chrome 브라우저 객체
    """

    # ChromeOptions: 브라우저 실행 옵션을 담는 객체
    options = webdriver.ChromeOptions()

    if headless:
        # 창을 숨기고 백그라운드 실행 (서버 환경에서 유용)
        options.add_argument("--headless=new")

    # --no-sandbox: 리눅스/도커 환경에서 Chrome 실행 시 필요한 옵션
    options.add_argument("--no-sandbox")

    # --disable-dev-shm-usage: 메모리 부족 오류 방지 옵션
    options.add_argument("--disable-dev-shm-usage")

    # 브라우저 창 초기 크기 설정 (너무 작으면 요소가 가려질 수 있음)
    options.add_argument("--window-size=1400,900")

    # ChromeDriverManager: 현재 Chrome 버전에 맞는 드라이버를 자동으로 다운로드/설치
    # Service: ChromeDriver 실행을 관리하는 객체
    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options
    )

    # implicitly_wait: 요소를 찾을 때 최대 10초까지 자동으로 기다림
    # (페이지 로딩 중에 요소가 아직 없을 때 바로 오류내지 않고 대기)
    driver.implicitly_wait(10)

    return driver


# ══════════════════════════════════════════════════════════════════════════
# [함수 2] login — GC Labs 사이트 로그인
# ══════════════════════════════════════════════════════════════════════════
def login(driver: webdriver.Chrome, user_id: str, password: str, log_fn=print):
    """
    GC Labs 사이트에 로그인하는 함수

    매개변수:
        driver   : setup_driver()로 만든 Chrome 브라우저 객체
        user_id  : 로그인 아이디 (문자열)
        password : 로그인 비밀번호 (문자열)
        log_fn   : 로그 출력 함수 (기본값: print / GUI에서는 화면 출력 함수로 교체됨)
    """
    log_fn("로그인 중...")

    # 로그인 페이지로 이동
    driver.get(URL_LOGIN)

    # WebDriverWait: 특정 조건이 만족될 때까지 최대 15초 기다리는 객체
    wait = WebDriverWait(driver, 15)

    # 아이디 입력창이 화면에 나타날 때까지 대기 (페이지 로딩 완료 확인용)
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_ID_INPUT)))

    # 아이디/비밀번호 입력
    # find_element: CSS 셀렉터로 HTML 요소를 찾음
    # send_keys: 찾은 입력창에 텍스트를 입력
    driver.find_element(By.CSS_SELECTOR, SEL_ID_INPUT).send_keys(user_id)
    driver.find_element(By.CSS_SELECTOR, SEL_PW_INPUT).send_keys(password)

    # 로그인 버튼 클릭
    # 주의: 사이트에 배너/팝업 이미지가 버튼 위를 가리는 경우가 있어서
    #       일반 .click() 대신 JavaScript로 직접 클릭 실행 (가려져도 동작함)
    login_btn = driver.find_element(By.CSS_SELECTOR, SEL_LOGIN_BTN)
    driver.execute_script("arguments[0].click();", login_btn)
    # arguments[0]: JS에 전달된 첫 번째 인자(=login_btn 요소)를 의미

    # 로그인 성공 시 도메인이 gclabs.co.kr → gclabs.net 으로 바뀜
    # URL에 "gclabs.net" 이 포함될 때까지 대기
    wait.until(EC.url_contains("gclabs.net"))
    log_fn("로그인 완료 ✅")


# ══════════════════════════════════════════════════════════════════════════
# [함수 3] read_input_excel — 고객 목록 엑셀 읽기
# ══════════════════════════════════════════════════════════════════════════
def read_input_excel(path: str, col_id: str, col_name: str):
    """
    고객 목록 엑셀 파일을 읽어 조회 날짜와 DataFrame을 반환하는 함수

    파일명 규칙: yyyymmdd.xlsx (예: 20260509.xlsx)
    → 파일명에서 날짜를 자동으로 파싱함 (파일 내부에 날짜 셀 불필요)

    엑셀 구조:
        1행: 헤더 (차트번호, 수신자명, ...)
        2행~: 실제 데이터 (55598, 홍길동, ...)

    매개변수:
        path     : 엑셀 파일의 전체 경로 (예: C:/Users/.../20260509.xlsx)
        col_id   : 차트번호 컬럼명 (예: "차트번호")
        col_name : 수신자명 컬럼명 (예: "수신자명")

    반환값:
        search_date (str)      : "2026-05-09" 형식의 날짜 문자열
        df_customers (DataFrame): 고객 목록 데이터
    """

    # os.path.basename: 전체 경로에서 파일명만 추출 (예: "20260509.xlsx")
    # os.path.splitext: 파일명을 이름과 확장자로 분리 → [0]이 이름 부분
    filename = os.path.splitext(os.path.basename(path))[0]  # "20260509"

    try:
        # pd.to_datetime: 문자열을 날짜 객체로 변환
        # format="%Y%m%d": 입력 형식 지정 (%Y=4자리연도, %m=2자리월, %d=2자리일)
        # strftime: 날짜 객체를 원하는 형식의 문자열로 변환 → "2026-05-09"
        search_date = pd.to_datetime(filename, format="%Y%m%d").strftime("%Y-%m-%d")
    except ValueError:
        # 파일명이 날짜 형식이 아닐 경우 명확한 오류 메시지 발생
        raise ValueError(f"파일명이 yyyymmdd 형식이 아닙니다: {filename}")

    # pd.read_excel: 엑셀 파일을 DataFrame(표 형태의 데이터 구조)으로 읽기
    # header=0: 0번째 행(첫 번째 줄)을 컬럼명으로 사용
    # dtype={col_id: str}: 차트번호 컬럼을 문자열로 강제 읽기
    #   (숫자로 읽으면 앞자리 0이 사라지는 문제 방지 - 예: 01234 → 1234)
    df = pd.read_excel(path, header=0, dtype={col_id: str})

    # ── 컬럼명 불일치 검사 ──────────────────────────────────────────────
    # GUI에서 입력한 컬럼명이 실제 엑셀의 헤더와 다를 경우 명확한 안내 제공
    if col_id not in df.columns:
        raise ValueError(
            f"엑셀에서 '{col_id}' 컬럼을 찾을 수 없습니다.\n"
            f"실제 컬럼명: {list(df.columns)}\n"
            f"GUI의 '고객ID 컬럼' 값을 실제 컬럼명으로 수정해주세요."
        )
    if col_name not in df.columns:
        raise ValueError(
            f"엑셀에서 '{col_name}' 컬럼을 찾을 수 없습니다.\n"
            f"실제 컬럼명: {list(df.columns)}\n"
            f"GUI의 '이름 컬럼' 값을 실제 컬럼명으로 수정해주세요."
        )

    # 차트번호를 항상 5자리 문자열로 정규화
    # .astype(str): 숫자형이면 문자열로 변환
    # .str.strip(): 앞뒤 공백 제거
    # .str.zfill(5): 5자리 미만이면 앞에 '0'을 채움 (예: "123" → "00123")
    df[col_id] = df[col_id].astype(str).str.strip().str.zfill(5)

    return search_date, df


# ══════════════════════════════════════════════════════════════════════════
# [함수 4] parse_result_table — 검사결과 HTML 테이블 파싱
# ══════════════════════════════════════════════════════════════════════════
def parse_result_table(html: str) -> list[dict]:
    """
    검사결과 테이블의 HTML 소스를 분석해서
    TEST_NAME_MAP에 정의된 8개 항목만 추출해 반환

    추출 필드: 검사명, 결과값만 (판정/단위/참고치/입력일자 제외)

    매개변수:
        html (str): testResultList1 tbody의 outerHTML 문자열

    반환값:
        list[dict]: {"검사명": 엑셀컬럼명, "결과": 결과값} 딕셔너리 리스트
        예) [{"검사명": "FSH", "결과": "7.3"}, {"검사명": "vitD", "결과": "66.7"}]
    """
    soup = BeautifulSoup(html, "html.parser")
    rows = soup.select("tr.rowColor2")
    results = []

    for tr in rows:
        tds = tr.find_all("td", recursive=False)
        if len(tds) < 3:
            continue

        # 그룹헤더 행 스킵 (DIFF Count, Urine Routine 같은 카테고리 제목)
        name_td = tds[1]
        if "upTstcdBorder" in name_td.get("class", []):
            continue

        # 검사명 추출 후 【코드】 제거
        raw_name  = name_td.get_text(separator=" ", strip=True)
        test_name = re.sub(r"【.*?】", "", raw_name).strip()

        # TEST_NAME_MAP에 없는 항목은 무시 (8개 항목만 수집)
        if test_name not in TEST_NAME_MAP:
            continue

        # 결과값 추출 (<font> 태그 안에 있어도 텍스트만 추출)
        # strip=False로 줄바꿈 유지 후 첫 줄만 사용
        # 예) HbA1c → "NGSP: 5.6\nIFCC: 38\neAG: 114\n..." → "NGSP: 5.6"
        result_val = tds[2].get_text(strip=False).split("\n")[0].strip()

        results.append({
            "검사명": TEST_NAME_MAP[test_name],  # 웹 이름 → 엑셀 컬럼명으로 변환
            "결과":   result_val,
        })

    return results


# ══════════════════════════════════════════════════════════════════════════
# [함수 5] search_patient — 단일 고객 검사결과 조회
# ══════════════════════════════════════════════════════════════════════════
def search_patient(
    driver: webdriver.Chrome,
    search_date: str,
    patient_id: str,
    log_fn=print
) -> list[dict]:
    """
    날짜 + 차트번호로 검사결과를 조회하는 함수

    날짜 + 차트번호 조합으로 결과가 1건으로 특정되므로
    목록에서 첫 번째 행을 바로 클릭해서 결과를 가져옴

    매개변수:
        driver      : Chrome 브라우저 객체
        search_date : "2026-05-09" 형식의 조회 날짜
        patient_id  : 차트번호 5자리 문자열 (예: "55598")
        log_fn      : 로그 출력 함수

    반환값:
        list[dict]: [{"검사명": "FSH", "결과": "7.3"}, ...] 형태의 검사항목 리스트
        결과 없으면 빈 리스트 [] 반환
    """
    wait = WebDriverWait(driver, 15)
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_REG_INPUT)))

    # ── 1. 기간 라디오 선택 ───────────────────────────────────────────
    radio = driver.find_element(By.CSS_SELECTOR, SEL_DATE_RADIO)
    if not radio.is_selected():
        driver.execute_script("arguments[0].click();", radio)
        time.sleep(0.3)

    # ── 2. 날짜 입력 (시작일: 파일명 날짜 / 종료일: +2일) ─────────────
    start_dt = datetime.strptime(search_date, "%Y-%m-%d")
    end_dt   = start_dt + timedelta(days=2)
    end_date = end_dt.strftime("%Y-%m-%d")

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
    time.sleep(0.2)

    # ── 3. 차트번호 입력 ─────────────────────────────────────────────
    reg_input = driver.find_element(By.CSS_SELECTOR, SEL_REG_INPUT)
    reg_input.clear()
    reg_input.send_keys(patient_id)

    # ── 4. 조회 버튼 클릭 후 결과 행 대기 ────────────────────────────
    driver.find_element(By.CSS_SELECTOR, SEL_SEARCH_BTN).click()

    try:
        wait.until(EC.presence_of_element_located((
            By.CSS_SELECTOR,
            f"{SEL_LIST_TABLE} tbody tr.even, {SEL_LIST_TABLE} tbody tr.odd"
        )))
    except Exception:
        log_fn("  ⚠ 조회 결과 없음")
        return []

    time.sleep(0.3)  # 렌더링 완료 대기

    # ── 5. 첫 번째 결과 행 클릭 → 검사결과 패널 로딩 ───────────────────
    # 날짜 + 차트번호로 1건으로 특정되므로 첫 번째 행만 사용
    #
    # 클릭 전략:
    #   1단계: JS scrollIntoView로 행을 화면 중앙으로 이동 (헤더에 가려지지 않게)
    #   2단계: ActionChains로 실제 마우스 클릭 시뮬레이션
    #          → 사이트의 클릭 이벤트 핸들러가 제대로 동작하려면 실제 클릭이어야 함
    #          → JS click()은 이벤트 핸들러를 못 건드리는 경우가 있음
    first_row = driver.find_element(
        By.CSS_SELECTOR,
        f"{SEL_LIST_TABLE} tbody tr.even, {SEL_LIST_TABLE} tbody tr.odd"
    )

    # 행을 화면 중앙으로 스크롤 (헤더/다른 요소에 가려지지 않도록)
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", first_row)
    time.sleep(0.3)  # 스크롤 완료 대기

    # ActionChains: 실제 마우스처럼 요소로 이동 후 클릭
    ActionChains(driver).move_to_element(first_row).click().perform()

    # 오른쪽 결과 패널(#testResultList1)에 실제 검사항목 행이 나타날 때까지 대기
    # - 단순 time.sleep이 아닌 실제 데이터 로딩 완료를 확인
    try:
        wait.until(EC.presence_of_element_located((
            By.CSS_SELECTOR,
            f"{SEL_RESULT_BODY} tr.rowColor2"  # 검사결과 행이 하나라도 나타나면 통과
        )))
    except Exception:
        log_fn("  ⚠ 검사결과 패널 로딩 실패")
        return []

    time.sleep(0.3)  # 전체 렌더링 완료 대기

    # ── 6. 결과 테이블 파싱 ──────────────────────────────────────────
    result_tbody = driver.find_element(By.CSS_SELECTOR, SEL_RESULT_BODY)
    tbody_html   = result_tbody.get_attribute("outerHTML")
    parsed       = parse_result_table(tbody_html)
    log_fn(f"  {len(parsed)}개 항목 수집")

    return parsed


# ══════════════════════════════════════════════════════════════════════════
# [함수 6] flatten_patient — 환자 결과를 엑셀 1셀 텍스트로 변환
# ══════════════════════════════════════════════════════════════════════════
def flatten_patient(items: list[dict]) -> dict:
    """
    검사항목 리스트를 엑셀 한 셀 텍스트로 변환하는 함수

    출력 형태 (한 셀 안에):
        FSH: 7.3
        LH: 5.8
        E2: X
        Tes: 9.91
        DHEA-S: 65.3
        IGF-1: 137.0
        HbA1c: NGSP: 5.6
        vitD: 66.7

    - 결과가 없는 항목은 "X" 로 표시
    - TEST_NAME_MAP 순서대로 출력

    매개변수:
        items (list[dict]): search_patient()의 반환값 (검사항목 리스트)

    반환값:
        {"검사결과": "FSH: 7.3\nLH: 5.8\n..."} 형태의 딕셔너리
    """
    # 8개 항목을 순서대로 "X"로 초기화
    collected = {col: "X" for col in TEST_NAME_MAP.values()}

    for item in items:
        col_name = item["검사명"]  # 이미 TEST_NAME_MAP으로 변환된 컬럼명
        if col_name in collected:
            collected[col_name] = item["결과"]

    lines = [f"{name}: {val}" for name, val in collected.items()]
    return {"검사결과": "\n".join(lines)}


# ══════════════════════════════════════════════════════════════════════════
# [함수 7] run_automation — 전체 자동화 실행 (GUI에서 호출하는 메인 함수)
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
    GUI(main.py)의 _start() 메서드에서 별도 스레드로 호출됨

    실행 순서:
        [1/4] 엑셀 파일 읽기 → 날짜 + 고객 목록 추출
        [2/4] 브라우저 시작 + 로그인
        [3/4] 고객 순회 → 각 고객 검색 → 결과 수집
        [4/4] 결과를 엑셀 파일로 저장

    매개변수:
        user_id     : GC Labs 로그인 아이디
        password    : GC Labs 로그인 비밀번호
        excel_path  : 고객 목록 엑셀 파일 경로 (yyyymmdd.xlsx)
        col_id      : 차트번호 컬럼명
        col_name    : 수신자명 컬럼명
        output_path : 결과 저장 엑셀 경로
        log_fn      : 로그 출력 함수 (GUI 화면에 실시간 표시)
        progress_fn : 진행률 업데이트 함수 (progress_fn(현재, 전체) 형태로 호출)
                      None이면 진행률 업데이트 안 함
        stop_flag   : 중단 여부를 확인하는 함수 (stop_flag() → True면 중단)
                      None이면 중단 기능 없음

    반환값:
        output_path (str): 저장된 결과 파일 경로
    """

    log_fn("=" * 45)
    log_fn("  GC Labs 자동 조회 시작")
    log_fn("=" * 45)

    # ── [1/4] 엑셀 읽기 ──────────────────────────────────────────────
    log_fn("\n[1/4] 엑셀 파일 읽는 중...")
    search_date, df_customers = read_input_excel(excel_path, col_id, col_name)
    total = len(df_customers)  # 전체 고객 수
    log_fn(f"  조회 날짜: {search_date}")
    log_fn(f"  총 {total}명")

    # ── [2/4] 브라우저 시작 & 로그인 ─────────────────────────────────
    log_fn("\n[2/4] 브라우저 시작...")
    driver = setup_driver(headless=False)  # 브라우저 창이 보이게 실행
    all_flat = []  # 모든 고객의 결과를 담을 리스트

    try:
        # 로그인
        login(driver, user_id, password, log_fn)

        # 로그인 직후 팝업 닫기
        # 크롬 자체 보안 팝업 (HTML 접근 불가)
        # pyautogui: OS 레벨에서 실제 키보드 입력 시뮬레이션
        import pyautogui
        time.sleep(2)        # 팝업이 완전히 뜰 때까지 대기
        pyautogui.press('enter')  # 실제 Enter 키 입력
        time.sleep(0.5)      # 팝업 닫힘 대기
        log_fn("팝업 닫음 ✅")

        # 로그인 후 조회 페이지로 이동 (최초 1회만 - 이후는 재이동 없이 검색만 반복)
        driver.get(URL_MAIN)
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, SEL_REG_INPUT))
        )

        # ── [3/4] 고객별 순회 조회 ───────────────────────────────────
        log_fn("\n[3/4] 고객별 조회 시작...")

        # enumerate(): 인덱스(i)와 값을 동시에 순회
        # df_customers.iterrows(): DataFrame의 각 행을 (인덱스, 행데이터) 튜플로 반환
        # (_, row): 앞의 인덱스는 사용 안 하므로 _ 로 무시, 행데이터만 row로 받음
        for i, (_, row) in enumerate(df_customers.iterrows()):

            # 중단 버튼 눌렸는지 확인 (stop_flag가 있고 True를 반환하면 중단)
            if stop_flag and stop_flag():
                log_fn("\n⛔ 사용자 중단 요청")
                break

            pid  = str(row[col_id]).strip()    # 차트번호
            name = str(row[col_name]).strip()  # 수신자명
            log_fn(f"\n  [{i + 1}/{total}] {name} ({pid})")

            try:
                # 날짜 + 차트번호로 검사결과 조회 → 항목 리스트 반환
                items = search_patient(driver, search_date, pid, log_fn)
                # 8개 항목을 한 셀 텍스트로 변환
                flat = flatten_patient(items)
                flat[col_id]   = pid
                flat[col_name] = name

            except Exception as e:
                # 개별 고객 오류는 전체를 멈추지 않고 오류 내용만 기록 후 계속 진행
                log_fn(f"  ❌ 오류: {e}")
                flat = {col_id: pid, col_name: name, "_오류": str(e)}

            all_flat.append(flat)  # 결과 리스트에 추가

            # 진행률 업데이트 (GUI 프로그레스바 갱신)
            if progress_fn:
                progress_fn(i + 1, total)

    finally:
        # try 블록이 정상/오류/중단 어떤 경우에도 반드시 브라우저 종료
        driver.quit()

    # ── [4/4] 결과 엑셀 저장 ─────────────────────────────────────────
    log_fn("\n[4/4] 결과 저장 중...")

    # pd.DataFrame(all_flat): 딕셔너리 리스트를 표 형태의 DataFrame으로 변환
    df_results = pd.DataFrame(all_flat)

    # 차트번호, 이름을 맨 앞 컬럼으로 배치 (가독성)
    front_cols = [col_id, col_name]
    # 리스트 컴프리헨션: front_cols 에 없는 나머지 컬럼들만 선택
    other_cols = [c for c in df_results.columns if c not in front_cols]
    df_results = df_results[front_cols + other_cols]  # 컬럼 순서 재배치

    # to_excel: DataFrame을 엑셀 파일로 저장
    # index=False: 행 번호(0,1,2...) 컬럼은 저장하지 않음
    df_results.to_excel(output_path, index=False)

    log_fn(f"\n{'=' * 45}")
    log_fn(f"  ✅ 완료! 저장: {output_path}")
    log_fn(f"{'=' * 45}")

    return output_path
