"""
automation.py — GC Labs 검사결과 자동 조회 핵심 로직
"""

import re
import time
import os
import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager

# ─────────────────────────────────────────────
# 사이트 셀렉터 상수
# ─────────────────────────────────────────────
URL_LOGIN       = "https://www.gclabs.co.kr/"
URL_MAIN        = "https://www.gclabs.net/Shared/Main"

SEL_ID_INPUT    = "#userid"
SEL_PW_INPUT    = "#passwd"
SEL_LOGIN_BTN   = "button.btn.btn-green"

SEL_DATE_RADIO  = "#requestDateRadios2"   # 기간 라디오
SEL_DATE_START  = "#reqDaStart"
SEL_DATE_END    = "#reqDaEnd"
SEL_REG_INPUT   = "#inputChatNo"
SEL_SEARCH_BTN  = "#btn_search"

SEL_LIST_TABLE  = "#leftGridReqNo"        # 목록 테이블
SEL_RESULT_BODY = "#testResultList1"      # 결과 tbody

# 혈액검사 파싱 시 제외할 추적검사 항목 (별도 컬럼으로 처리)
TRACKING_TESTS  = {"FSH", "LH"}


# ─────────────────────────────────────────────
# 드라이버 설정
# ─────────────────────────────────────────────
def setup_driver(headless: bool = False) -> webdriver.Chrome:
    options = webdriver.ChromeOptions()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1400,900")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options
    )
    driver.implicitly_wait(10)
    return driver


# ─────────────────────────────────────────────
# 로그인
# ─────────────────────────────────────────────
def login(driver: webdriver.Chrome, user_id: str, password: str, log_fn=print):
    log_fn("로그인 중...")
    driver.get(URL_LOGIN)

    wait = WebDriverWait(driver, 15)
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_ID_INPUT)))

    driver.find_element(By.CSS_SELECTOR, SEL_ID_INPUT).send_keys(user_id)
    driver.find_element(By.CSS_SELECTOR, SEL_PW_INPUT).send_keys(password)
    driver.find_element(By.CSS_SELECTOR, SEL_LOGIN_BTN).click()

    # gclabs.net 도메인으로 전환 대기
    wait.until(EC.url_contains("gclabs.net"))
    log_fn("로그인 완료 ✅")


# ─────────────────────────────────────────────
# 엑셀에서 날짜 + 고객목록 읽기
# ─────────────────────────────────────────────
def read_input_excel(path: str, col_id: str, col_name: str):
    """
    파일명(yyyymmdd.xlsx)에서 날짜 파싱
    헤더 1행, 고객ID / 고객이름 컬럼 읽기
    """
    filename = os.path.splitext(os.path.basename(path))[0]  # "20260509"
    try:
        search_date = pd.to_datetime(filename, format="%Y%m%d").strftime("%Y-%m-%d")
    except ValueError:
        raise ValueError(f"파일명이 yyyymmdd 형식이 아닙니다: {filename}")

    df = pd.read_excel(path, header=0, dtype={col_id: str})
    df[col_id] = df[col_id].astype(str).str.strip().str.zfill(5)
    return search_date, df


# ─────────────────────────────────────────────
# 결과 테이블 HTML 파싱 → dict 리스트 반환
# ─────────────────────────────────────────────
def parse_result_table(html: str) -> list[dict]:
    """
    testResultList1 tbody HTML을 받아
    각 검사항목을 dict로 반환
    skip: upTstcdBorder 클래스 행 (그룹헤더, 결과값 없는 타이틀 행)
    """
    soup = BeautifulSoup(html, "html.parser")
    rows = soup.select("tr.rowColor2")
    results = []

    for tr in rows:
        tds = tr.find_all("td", recursive=False)
        if len(tds) < 7:
            continue

        # 그룹헤더 행 스킵
        name_td = tds[1]
        if "upTstcdBorder" in name_td.get("class", []):
            continue

        # 검사명: span【코드】제거
        raw_name = name_td.get_text(separator=" ", strip=True)
        test_name = re.sub(r"【.*?】", "", raw_name).strip()

        # 결과: <font> 태그 포함 텍스트 추출
        result_td = tds[2]
        result_val = result_td.get_text(strip=True)

        # 판정: span.label 텍스트 (H / L / 빈값)
        판정_td = tds[3]
        판정_span = 판정_td.find("span", class_="label")
        판정 = 판정_span.get_text(strip=True) if 판정_span else ""

        단위    = tds[4].get_text(strip=True)
        참고치  = tds[5].get_text(separator=" ", strip=True)
        입력일자 = tds[6].get_text(strip=True)

        results.append({
            "검사명":  test_name,
            "결과":    result_val,
            "판정":    판정,
            "단위":    단위,
            "참고치":  참고치,
            "입력일자": 입력일자,
        })

    return results


# ─────────────────────────────────────────────
# 단일 고객 조회 → {sort_key: [검사결과...]} 반환
# ─────────────────────────────────────────────
def search_patient(
    driver: webdriver.Chrome,
    search_date: str,
    patient_id: str,
    log_fn=print
) -> dict:
    """
    의뢰번호 오름차순 정렬된 dict 반환
    {
      "202605091115395": [ {검사명, 결과, 판정, ...}, ... ],
      "202605091115396": [ ... ],
      ...
    }
    """
    wait = WebDriverWait(driver, 15)

    # 1. 조회 페이지 이동
    driver.get(URL_MAIN)
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_REG_INPUT)))
    time.sleep(0.5)

    # 2. 기간 라디오 선택
    radio = driver.find_element(By.CSS_SELECTOR, SEL_DATE_RADIO)
    if not radio.is_selected():
        driver.execute_script("arguments[0].click();", radio)

    # 3. 날짜 입력 (datepicker → JS로 직접 설정)
    driver.execute_script(
        f"document.querySelector('{SEL_DATE_START}').value = '{search_date}';"
        f"document.querySelector('{SEL_DATE_END}').value = '{search_date}';"
    )

    # 4. 등록번호 입력 & 검색
    reg_input = driver.find_element(By.CSS_SELECTOR, SEL_REG_INPUT)
    reg_input.clear()
    reg_input.send_keys(patient_id)
    driver.find_element(By.CSS_SELECTOR, SEL_SEARCH_BTN).click()
    time.sleep(1.5)

    # 5. 목록 테이블 확인
    try:
        wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_LIST_TABLE)))
    except Exception:
        log_fn("  ⚠ 목록 테이블 없음 (결과 없음)")
        return {}

    list_rows = driver.find_elements(
        By.CSS_SELECTOR,
        f"{SEL_LIST_TABLE} tbody tr.even, {SEL_LIST_TABLE} tbody tr.odd"
    )

    if not list_rows:
        log_fn("  ⚠ 조회 결과 없음")
        return {}

    # 6. 의뢰번호 수집 후 오름차순 정렬
    row_info = []
    for tr in list_rows:
        req_no_div = tr.find_element(By.CSS_SELECTOR, "td.tdReqNo div")
        req_no = req_no_div.text.strip()          # "20260509-111-5395"
        sort_key = req_no.replace("-", "")         # "202605091115395"
        row_info.append((sort_key, req_no, tr))

    row_info.sort(key=lambda x: x[0])
    log_fn(f"  목록 {len(row_info)}건 발견")

    # 7. 각 행 클릭 → 결과 파싱
    patient_results = {}

    for sort_key, req_no, tr in row_info:
        try:
            driver.execute_script("arguments[0].scrollIntoView();", tr)
            tr.click()
            time.sleep(1.2)

            result_tbody = driver.find_element(By.CSS_SELECTOR, SEL_RESULT_BODY)
            tbody_html = result_tbody.get_attribute("outerHTML")

            parsed = parse_result_table(tbody_html)
            patient_results[sort_key] = parsed
            log_fn(f"    의뢰번호 {req_no}: {len(parsed)}항목")

        except Exception as e:
            log_fn(f"    ⚠ {req_no} 파싱 실패: {e}")
            patient_results[sort_key] = []

    return patient_results


# ─────────────────────────────────────────────
# 환자 결과 → 1행(flat dict) 변환
# ─────────────────────────────────────────────
def flatten_patient(patient_results: dict) -> dict:
    """
    의뢰번호 오름차순:
      첫 번째 → 혈액검사 컬럼 (FSH/LH 제외)
      나머지  → 추적검사 (FSH_0분_결과, LH_0분_결과, FSH_30분_결과 ...)
    """
    flat = {}
    sorted_keys = sorted(patient_results.keys())

    for idx, key in enumerate(sorted_keys):
        items = patient_results[key]

        if idx == 0:
            # 혈액검사: 추적검사 항목(FSH/LH) 제외
            for item in items:
                name = item["검사명"]
                if name in TRACKING_TESTS:
                    continue
                flat[f"{name}_결과"]   = item["결과"]
                flat[f"{name}_판정"]   = item["판정"]
                flat[f"{name}_단위"]   = item["단위"]
                flat[f"{name}_참고치"] = item["참고치"]
        else:
            # 추적검사: 0분 / 30분 / 60분
            minutes = (idx - 1) * 30
            label = f"{minutes}분"
            for item in items:
                name = item["검사명"]
                flat[f"{name}_{label}_결과"] = item["결과"]
                flat[f"{name}_{label}_판정"] = item["판정"]

    return flat


# ─────────────────────────────────────────────
# 메인 실행 함수 (GUI에서 호출)
# ─────────────────────────────────────────────
def run_automation(
    user_id: str,
    password: str,
    excel_path: str,
    col_id: str,
    col_name: str,
    output_path: str,
    log_fn=print,
    progress_fn=None,   # progress_fn(current, total)
    stop_flag=None,     # stop_flag() → True 면 중단
):
    log_fn("=" * 45)
    log_fn("  GC Labs 자동 조회 시작")
    log_fn("=" * 45)

    # 1. 엑셀 읽기
    log_fn("\n[1/4] 엑셀 파일 읽는 중...")
    search_date, df_customers = read_input_excel(excel_path, col_id, col_name)
    total = len(df_customers)
    log_fn(f"  조회 날짜: {search_date}")
    log_fn(f"  총 {total}명")

    # 2. 브라우저 시작 & 로그인
    log_fn("\n[2/4] 브라우저 시작...")
    driver = setup_driver(headless=False)
    all_flat = []

    try:
        login(driver, user_id, password, log_fn)
        log_fn("\n[3/4] 고객별 조회 시작...")

        # ✅ 수정: enumerate 사용으로 순번 정확히 카운트
        for i, (_, row) in enumerate(df_customers.iterrows()):
            if stop_flag and stop_flag():
                log_fn("\n⛔ 사용자 중단 요청")
                break

            pid  = str(row[col_id]).strip()
            name = str(row[col_name]).strip()
            log_fn(f"\n  [{i + 1}/{total}] {name} ({pid})")

            try:
                patient_results = search_patient(driver, search_date, pid, log_fn)
                flat = flatten_patient(patient_results)
                flat[col_id]   = pid
                flat[col_name] = name
            except Exception as e:
                log_fn(f"  ❌ 오류: {e}")
                flat = {col_id: pid, col_name: name, "_오류": str(e)}

            all_flat.append(flat)

            if progress_fn:
                progress_fn(i + 1, total)

    finally:
        driver.quit()

    # 4. 결과 저장
    log_fn("\n[4/4] 결과 저장 중...")
    df_results = pd.DataFrame(all_flat)

    # 고객ID, 이름을 맨 앞 컬럼으로
    front_cols = [col_id, col_name]
    other_cols = [c for c in df_results.columns if c not in front_cols]
    df_results = df_results[front_cols + other_cols]
    df_results.to_excel(output_path, index=False)

    log_fn(f"\n{'=' * 45}")
    log_fn(f"  ✅ 완료! 저장: {output_path}")
    log_fn(f"{'=' * 45}")

    return output_path
