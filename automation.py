"""
automation.py
=============
GC Labs 검사결과 자동 조회 - 핵심 로직 파일

이 파일이 하는 일:
  1. 엑셀 파일명 또는 PDF 제목에서 날짜를 읽고 차트번호와 이름을 가져온다
  2. Chrome 브라우저를 자동으로 열어 GC Labs 사이트에 로그인한다
  3. 각 고객의 차트번호와 날짜로 검사결과를 조회한다
     - 날짜: 파일명 날짜(시작일) ~ 파일명 날짜 + N일(종료일, 기본 +4일)
     - 차트번호: 명단의 차트번호
  4. 기본 혈액검사 8종과 간호팀의 표시 조건에 해당하는 혈액·소변 결과를 정리한다
  5. 추출한 결과를 보기 좋게 서식 적용된 엑셀 파일로 저장한다 (없는 항목은 X 표시)

GUI(main.py)에서 run_automation() 함수를 호출하는 방식으로 사용됨
"""

from collections import Counter, defaultdict
from decimal import Decimal
import unicodedata
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile
from datetime import datetime, timedelta

import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from selenium import webdriver
from selenium.common.exceptions import StaleElementReferenceException, TimeoutException, WebDriverException
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from webdriver_manager.chrome import ChromeDriverManager

# ══════════════════════════════════════════════════════════════════════════
# 사이트 URL 상수
# ══════════════════════════════════════════════════════════════════════════
URL_LOGIN = "https://www.gclabs.co.kr/"
URL_MAIN = "https://www.gclabs.net/Shared/Main"

# ══════════════════════════════════════════════════════════════════════════
# CSS 셀렉터 상수
# ══════════════════════════════════════════════════════════════════════════
SEL_ID_INPUT = "#userid"
SEL_PW_INPUT = "#passwd"
SEL_LOGIN_BTN = "button.btn.btn-green"

SEL_DATE_RADIO = "#requestDateRadios2"
SEL_DATE_START = "#reqDaStart"
SEL_DATE_END = "#reqDaEnd"
SEL_REG_INPUT = "#inputChatNo"
SEL_SEARCH_BTN = "#btn_search"

SEL_LIST_TABLE = "#leftGridReqNo"
SEL_LIST_TBODY = "#leftGridReqNo tbody"
SEL_LIST_ROWS = "#leftGridReqNo tbody tr.even, #leftGridReqNo tbody tr.odd"
SEL_LIST_EMPTY = "#leftGridReqNo tbody td.dataTables_empty"
SEL_RESULT_BODY = "#testResultList1"

# ══════════════════════════════════════════════════════════════════════════
# 검사항목 매핑 테이블
# ══════════════════════════════════════════════════════════════════════════
PENDING_RESULT = "검사 미완"
BASIC_TESTS = ("FSH", "LH", "E2", "Testosterone", "DHEA-S [ECLIA]", "IGF-1", "HbA1c", "25-(OH) Vitamin D")

# (이하, 이상, 기준 단위). None인 방향에는 표시 기준이 없다.
BLOOD_LIMITS = {
    "TSH": ("0.27", "4.20", "μIU/mL"),
    "Free T4": ("0.92", "1.68", "ng/dL"),
    "Prolactin": (None, "100", "ng/mL"),
    "Platelet": ("150", None, "10³/μL"),
    "Cholesterol,total": (None, "200", "mg/dL"),
    "AST(SGOT)": (None, "40", "U/L"),
    "ALT(SGPT)": (None, "40", "U/L"),
    "Bilirubin, total": (None, "1.2", "mg/dL"),
    "BUN": (None, "21", "mg/dL"),
    "Creatinine": (None, "1.20", "mg/dL"),
    "Glucose(S)": (None, "100", "mg/dL"),
    "RBC(B)": ("4.10", "5.60", "10⁶/μL"),
    "WBC(B)": ("4.00", "10.00", "10³/μL"),
    "Hb": ("13.0", "18.0", "g/dL"),
}
URINE_TESTS = tuple(f"{name}(RU)" for name in (
    "Blood", "Glucose", "Nitrite", "Protein", "Ketone", "Urobilinogen", "Bilirubin", "WBC"
))


def _name_key(text):
    return "".join(text.split()).casefold()


TEST_NAMES = {_name_key(name): name for name in (*BASIC_TESTS, *BLOOD_LIMITS, "Hct", *URINE_TESTS)}
for alias, name in {
    "Estradiol(E2)": "E2", "Somatomedin-C(IGF-1)": "IGF-1",
    "Hemoglobin": "Hb", "Hematocrit": "Hct", "Platelet count": "Platelet",
}.items():
    TEST_NAMES[_name_key(alias)] = name


def _normalize_text(text: str) -> str:
    return " ".join(text.split())


NUMBER = r"[+-]?(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?"
COMPARATOR = r"(?:<=|>=|[<>≤≥])?"
NGSP = re.compile(rf"\bNGSP\s*[:：=]?\s*({COMPARATOR}\s*{NUMBER})(?![\d.,])(?=\s|%|$)", re.I)
MEASUREMENT = re.compile(rf"({COMPARATOR})\s*({NUMBER})\s*(.*?)")


def _unit_key(unit):
    return unicodedata.normalize("NFKC", unit).replace(" ", "").replace("^", "").casefold()


def _at_limit(name, value, unit=""):
    """True/False for a definite decision, None if the source needs review."""
    low, high, expected = BLOOD_LIMITS[name]
    match = MEASUREMENT.fullmatch(value)
    if not match:
        return None
    bound, raw, suffix = match.groups()
    if any(_unit_key(u) != _unit_key(expected) for u in (suffix, unit) if u):
        return None
    number = Decimal(raw.replace(",", ""))
    lower = Decimal(low) if low is not None else None
    upper = Decimal(high) if high is not None else None
    if bound in ("<", "<=", "≤"):
        if lower is not None and number <= lower:
            return True
        if lower is None and (number < upper or (number == upper and bound == "<")):
            return False
        return None
    if bound in (">", ">=", "≥"):
        if upper is not None and number >= upper:
            return True
        if upper is None and (number > lower or (number == lower and bound == ">")):
            return False
        return None
    return (lower is not None and number <= lower) or (upper is not None and number >= upper)


# ══════════════════════════════════════════════════════════════════════════
# [함수 1] setup_driver — Chrome 브라우저 초기 설정 및 실행
# ══════════════════════════════════════════════════════════════════════════
def setup_driver(headless: bool = False) -> webdriver.Chrome:
    """
    Selenium용 Chrome 브라우저를 설정하고 실행하는 함수.
    크롬 자체 비밀번호 저장/유출 경고 팝업을 옵션으로 차단해
    OS 레벨 키 입력(pyautogui) 없이 안정적으로 동작하도록 구성.
    """
    options = webdriver.ChromeOptions()

    if headless:
        options.add_argument("--headless=new")

    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1400,900")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-features=PasswordLeakDetection")

    prefs = {
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
        "profile.password_manager_leak_detection": False,
    }
    options.add_experimental_option("prefs", prefs)

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options,
    )
    # 명시적 대기(WebDriverWait)만 사용 (implicitly_wait 혼용 방지)
    return driver


# ══════════════════════════════════════════════════════════════════════════
# [함수 2] login — GC Labs 사이트 로그인
# ══════════════════════════════════════════════════════════════════════════
def login(driver: webdriver.Chrome, user_id: str, password: str, log_fn=print):
    """GC Labs 로그인 페이지에서 로그인 후 gclabs.net 이동을 대기."""
    log_fn("로그인 중...")
    driver.get(URL_LOGIN)

    wait = WebDriverWait(driver, 15)
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_ID_INPUT)))

    driver.find_element(By.CSS_SELECTOR, SEL_ID_INPUT).send_keys(user_id)
    driver.find_element(By.CSS_SELECTOR, SEL_PW_INPUT).send_keys(password)

    login_btn = driver.find_element(By.CSS_SELECTOR, SEL_LOGIN_BTN)
    driver.execute_script("arguments[0].click();", login_btn)

    wait.until(EC.url_contains("gclabs.net"))
    log_fn("로그인 완료")


# ══════════════════════════════════════════════════════════════════════════
# [함수 3] read_input_excel — 고객 목록 엑셀 읽기 + 날짜 파싱
# ══════════════════════════════════════════════════════════════════════════
def read_input_excel(path: str, col_id: str, col_name: str):
    """
    고객 목록 엑셀 파일을 읽어 조회 날짜와 정제된 고객 DataFrame을 반환.
    파일명에 8자리 날짜(yyyymmdd)가 포함되어 있으면 자동 파싱한다.
    """
    filename = os.path.splitext(os.path.basename(path))[0]
    dates = re.findall(r"(?<!\d)\d{8}(?!\d)", filename)
    if len(dates) != 1:
        raise ValueError("파일명에 조회 시작일(YYYYMMDD)을 하나만 넣어 주세요.")
    search_date = datetime.strptime(dates[0], "%Y%m%d").date().isoformat()
    if not col_id or not col_name or col_id == col_name:
        raise ValueError("차트번호 열과 환자 이름 열을 확인해 주세요.")
    # 제목 없는 명단의 첫 환자가 헤더로 소비되지 않도록 모든 행을 먼저 읽는다.
    df = pd.read_excel(path, header=None, dtype=str, keep_default_na=False)
    df = df.loc[~df.apply(lambda col: col.str.strip().eq("")).all(axis=1)]
    if df.empty or len(df.columns) < 2:
        raise ValueError("엑셀 A열에 차트번호, B열에 환자 이름을 입력해 주세요.")

    first = df.iloc[0].str.strip().tolist()
    if re.fullmatch(r"[0-9]+(?:\.0)?", first[0]):
        df = df.iloc[:, :2].copy()
    else:
        chart_headers = {col_id, "차트번호", "등록번호"}
        name_headers = {col_name, "수신자명", "수진자명", "환자명", "이름", "성명"}
        charts = [i for i, label in enumerate(first) if label in chart_headers]
        names = [i for i, label in enumerate(first) if label in name_headers]
        if len(charts) != 1 or len(names) != 1 or charts == names:
            raise ValueError("엑셀 첫 행을 확인해 주세요. 제목 없이 A열에 차트번호, B열에 이름을 입력할 수 있습니다.")
        df = df.iloc[1:, [charts[0], names[0]]].copy()
    df.columns = [col_id, col_name]
    ids = df[col_id].str.strip().str.replace(r"\.0$", "", regex=True)
    invalid = df.index[~ids.str.fullmatch(r"[0-9]+")]
    if len(invalid):
        rows = ", ".join(str(i + 1) for i in invalid)
        raise ValueError(f"차트번호가 비어 있거나 숫자가 아닌 엑셀 행: {rows}")
    df[col_id] = ids.str.zfill(5)
    df[col_name] = df[col_name].str.strip()

    return search_date, df.reset_index(drop=True)


# ══════════════════════════════════════════════════════════════════════════
# [함수 4] parse_result_table — 검사결과 HTML 파싱
# ══════════════════════════════════════════════════════════════════════════
# 녹십자에서 결과 셀에 덧붙이는 검체 안내. 안내 속 숫자는 측정값이 아니다.
GLUCOSE_COMMENT = re.compile(
    r"[ \t(]*Glucose\s*치는\s*약물\s*[,，]\s*호르몬\s*[,，]\s*"
    r"각종\s*질환\s*및\s*혈청\s*분리가\s*안\s*된\s*전혈을\s*"
    r"방치\s*시킬\s*경우\s*저하될\s*수\s*있습니다[.]?\s*\)?", re.I
)


def parse_result_table(html: str, unit_index=None) -> list[dict]:
    """
    결과 셀에서 지정 항목을 추출하고 HbA1c는 NGSP 값만 읽는다.
    """
    soup = BeautifulSoup(html, "html.parser")
    rows = soup.select("tr.rowColor2")
    results = []

    for tr in rows:
        tds = tr.find_all("td", recursive=False)
        if len(tds) < 3:
            continue

        name_td = tds[1]
        if "upTstcdBorder" in name_td.get("class", []):
            continue

        raw_name = name_td.get_text(separator=" ", strip=True)
        name = TEST_NAMES.get(_name_key(re.sub(r"【.*?】", "", raw_name)))
        if name is None:
            continue
        for br in tds[2].find_all("br"):
            br.replace_with("\n")
        cell = tds[2].get_text(" ", strip=True)
        if "".join(cell.split()).startswith(("결과완료예정일", "검사결과완료예정일")):
            value = PENDING_RESULT
        elif name == "HbA1c":
            match = NGSP.search(cell)
            value = match.group(1).strip() if match else ""
        else:
            value = _normalize_text(cell)
        if name == "Glucose(S)":
            value, removed = GLUCOSE_COMMENT.subn(" ", value)
            value = value.strip()
            if removed and not value:
                continue
        item = {"검사명": name, "결과": value}
        if name in BLOOD_LIMITS and unit_index is not None and unit_index < len(tds):
            item["단위"] = tds[unit_index].get_text(" ", strip=True)
        results.append(item)

    return results


# ══════════════════════════════════════════════════════════════════════════
# [함수 5] search_patient — 단일 고객 검사결과 조회
# ══════════════════════════════════════════════════════════════════════════
RESULT_COLUMNS = ("차트번호", "이름", "혈액검사결과")


def _grid_state(driver, selector):
    # Capture text and markup together, after pending jQuery requests settle.
    return driver.execute_script("""
        const body = document.querySelector(arguments[0]);
        if (!body || (window.jQuery && jQuery.active)) return null;
        const cell = body.querySelector('tr td');
        return cell && {cell, html: body.outerHTML, text: body.textContent};
    """, selector)


def _fresh_body(driver, selector, before, ready):
    def updated(d):
        state = _grid_state(d, selector)
        if not state:
            return False
        if before and state["cell"] == before["cell"] and state["text"] == before["text"]:
            return False
        return state["html"] if ready(BeautifulSoup(state["html"], "html.parser")) else False

    return WebDriverWait(driver, 15, ignored_exceptions=(StaleElementReferenceException,)).until(updated)


def _orders(html, patient_id, start, end, column_titles=None):
    table = BeautifulSoup(html, "html.parser")
    if column_titles is None:
        header = table.select_one("thead")
        # A grouped header needs the grid's leaf-column metadata.
        rows = header.find_all("tr", recursive=False) if header else []
        if len(rows) == 1 and not header.select('[colspan]:not([colspan="1"])'):
            column_titles = [c.get_text(" ", strip=True) or c.get("title", "")
                             for c in rows[0].find_all(["th", "td"], recursive=False)]
    def normalize(text):
        return re.sub(r"[\s._-]+", "", text).casefold()

    headers = [normalize(title) for title in column_titles or []]
    def index(*labels):
        for label in labels:
            key = normalize(label)
            if headers.count(key) == 1:
                return headers.index(key)
            if key in headers:
                break
        return None

    chart = index("차트번호", "등록번호", "차트No", "ChartNo", "차트넘버", "챠트번호",
                  "환자등록번호", "차트번호(등록번호)")
    date = index("의뢰일", "의뢰일자", "의뢰날짜", "의뢰일시", "접수일", "접수일자", "접수일시")
    number = index("의뢰번호", "접수번호")
    grouped = bool(table.select_one("tbody tr.reqDtRow"))
    if chart is None or (date is None and not grouped):
        missing = "·".join(k for k, v in (("차트번호", chart), ("의뢰일/접수일", date)) if v is None)
        titles = ", ".join(t for t in (column_titles or []) if t) or "읽힌 제목 없음"
        raise ValueError(f"웹 의뢰 목록에서 {missing} 열을 식별하지 못했습니다. 목록 제목: {titles}")
    orders = []
    group_date = ""
    saw_other_patient = False
    for row in table.select("tbody > tr"):
        classes = row.get("class", [])
        if "reqDtRow" in classes:
            label = row.find("td", recursive=False)
            match = re.fullmatch(r"검색일자\s*[:：]\s*(\d{4}-\d{2}-\d{2})",
                                 label.get_text(" ", strip=True) if label else "")
            group_date = match[1] if match else ""
            continue
        if not {"odd", "even"}.intersection(classes):
            continue
        cells = [td.get_text(" ", strip=True) for td in row.find_all("td", recursive=False)]
        if len(headers) != len(cells):
            raise ValueError("의뢰 목록의 열 구성이 변경되었습니다.")
        raw_chart = cells[chart]
        if re.fullmatch(r"[0-9]+", raw_chart) and raw_chart.zfill(5) != patient_id:
            saw_other_patient = True
            continue
        date_text = cells[date] if date is not None else group_date
        raw_date = re.fullmatch(r"(\d{4})[-./]?(\d{2})[-./]?(\d{2})(?:\s+.*)?", date_text)
        if not raw_date or not re.fullmatch(r"[0-9]+", raw_chart) or raw_chart.zfill(5) != patient_id:
            raise ValueError("조회 조건과 목록의 환자 또는 날짜가 일치하지 않습니다.")
        day = datetime.strptime("".join(raw_date.groups()), "%Y%m%d").date().isoformat()
        if not start <= day <= end:
            raise ValueError("조회 기간 밖의 의뢰가 표시되었습니다.")
        orders.append((day, cells[number] if number is not None else "", cells))
    if saw_other_patient and not orders:
        raise ValueError("조회 조건과 목록의 환자 또는 날짜가 일치하지 않습니다.")
    return orders


def _detail_matches(soup, patient_id, number):
    rows = soup.select("tr.rowColor2")
    if not rows or not soup.select_one("tr.rowColor2 > td:nth-of-type(3)"):
        return False
    if not soup.select_one(".hiddenTdReqNo, .hiddenTdChartNo"):
        return True  # Older layouts do not expose these identifiers.
    for row in rows:
        chart = row.select_one(".hiddenTdChartNo")
        order = row.select_one(".hiddenTdReqNo")
        if chart is None or order is None or not number:
            return False
        raw_chart = chart.get_text(strip=True)
        if not raw_chart.isascii() or not raw_chart.isdigit() or raw_chart.zfill(5) != patient_id:
            return False
        if order.get_text(strip=True).replace("-", "") != number.replace("-", ""):
            return False
    return True


def search_patient(driver, search_date, end_date, patient_id, log_fn=print):
    """검증한 의뢰별로 결과 행을 반환한다. 갱신 실패는 조회 오류로 처리한다."""
    wait = WebDriverWait(driver, 15)
    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SEL_REG_INPUT)))

    # 1. 기간 라디오 버튼 선택
    radio = driver.find_element(By.CSS_SELECTOR, SEL_DATE_RADIO)
    if not radio.is_selected():
        driver.execute_script("arguments[0].click();", radio)

    # 2. 날짜 입력 (jQuery datepicker 이벤트 강제 전파)
    driver.execute_script(
        """
        var start = document.querySelector(arguments[0]);
        var end   = document.querySelector(arguments[1]);
        start.value = arguments[2];
        end.value   = arguments[3];
        ['change', 'blur', 'input'].forEach(function(evt) {
            start.dispatchEvent(new Event(evt, { bubbles: true }));
            end.dispatchEvent(new Event(evt, { bubbles: true }));
        });
        """,
        SEL_DATE_START,
        SEL_DATE_END,
        search_date,
        end_date,
    )

    # 3. 차트번호 입력
    reg_input = driver.find_element(By.CSS_SELECTOR, SEL_REG_INPUT)
    reg_input.clear()
    reg_input.send_keys(patient_id)

    inputs = [(SEL_DATE_START, search_date), (SEL_DATE_END, end_date), (SEL_REG_INPUT, patient_id)]
    if not radio.is_selected() or any(driver.find_element(By.CSS_SELECTOR, selector).get_property("value") != expected
                                      for selector, expected in inputs):
        raise ValueError("화면에 입력된 기간 또는 차트번호가 조회 조건과 다릅니다.")
    wait.until(lambda d: d.execute_script("return !window.jQuery || !jQuery.active"))
    before = _grid_state(driver, SEL_LIST_TBODY)
    driver.find_element(By.CSS_SELECTOR, SEL_SEARCH_BTN).click()
    try:
        body = _fresh_body(driver, SEL_LIST_TBODY, before,
                           lambda soup: soup.select_one("td.dataTables_empty, tr.even, tr.odd"))
    except TimeoutException as exc:
        raise ValueError("의뢰 목록 갱신을 확인하지 못했습니다.") from exc
    empty = BeautifulSoup(body, "html.parser").select_one("td.dataTables_empty")
    if empty:
        label = _normalize_text(empty.get_text(" ", strip=True)).lower()
        if re.fullmatch(
            r"(?:조회된?|검색된?|해당)?\s*(?:조회|검색)?\s*(?:결과|데이터|자료|내역|정보|의뢰)"
            r"(?:가|이)?\s*없(?:습니다|음)[.!]?|no (?:matching records found|data available in table)"
            r"|(?:조회 결과\s*)?0건", label
        ):
            return []
        raise ValueError("의뢰 목록이 비어 있으나 조회 완료를 확인할 수 없습니다.")
    if driver.execute_script("""
        const t = document.querySelector(arguments[0]);
        if (!window.jQuery || !jQuery.fn.dataTable || !jQuery.fn.dataTable.isDataTable(t)) return false;
        return jQuery(t).DataTable().page.info().pages > 1;
    """, SEL_LIST_TABLE):
        raise ValueError("의뢰 목록이 여러 페이지입니다. 조회 기간을 줄여 주세요.")

    table = driver.find_element(By.CSS_SELECTOR, SEL_LIST_TABLE)
    # DataTables may render the visible header in a separate scrolling table.
    # Resolve each physical cell to its own column, including reordered columns.
    titles = driver.execute_script("""
        const t = arguments[0], dt = window.jQuery?.fn?.dataTable;
        if (!dt?.isDataTable(t)) return null;
        const api = jQuery(t).DataTable(), row = t.querySelector('tbody tr.odd, tbody tr.even');
        if (!row) return null;
        const titles = [];
        for (const cell of row.cells) {
            const idx = api.cell(cell).index();
            if (!idx) return null;
            const head = api.column(idx.column).header();
            if (!head) return null;
            const title = head.querySelector('.dt-column-title') || head;
            titles.push(title.textContent.trim() || head.title);
        }
        return titles;
    """, table)
    orders = _orders(table.get_attribute("outerHTML"), patient_id, search_date, end_date, titles or None)
    if not orders:
        raise ValueError("의뢰 목록을 확인할 수 없습니다.")
    output = []
    collected_orders = []
    for i, (day, number, expected) in enumerate(orders):
        record = {"의뢰일": day, "의뢰번호": number}
        try:
            rows = driver.find_elements(By.CSS_SELECTOR, SEL_LIST_ROWS)
            matches = []
            for row in rows:
                actual = BeautifulSoup(row.get_attribute("outerHTML"), "html.parser")
                if [td.get_text(" ", strip=True) for td in actual.tr.find_all("td", recursive=False)] == expected:
                    matches.append(row)
            if len(matches) != 1:
                raise ValueError("선택할 의뢰를 하나로 확인할 수 없습니다.")
            wait.until(lambda d: d.execute_script("return !window.jQuery || !jQuery.active"))
            before = _grid_state(driver, SEL_RESULT_BODY)
            ActionChains(driver).move_to_element(matches[0]).click().perform()
            html = _fresh_body(driver, SEL_RESULT_BODY, before,
                               lambda soup: _detail_matches(soup, patient_id, number))
            headers = driver.execute_script("""
                const table = document.querySelector(arguments[0]).closest('table');
                return Array.from(table?.tHead?.rows[table.tHead.rows.length - 1]?.cells || [],
                                  cell => cell.textContent.trim());
            """, SEL_RESULT_BODY)
            unit_index = next((i for i, header in enumerate(headers or [])
                               if _name_key(header) in {"단위", "unit", "units"}), None)
            items = parse_result_table(html, unit_index)
            collected_orders.append((record, items))
            record["조회상태"] = "조회 완료" if items else "대상 항목 없음"
        except (ValueError, WebDriverException) as exc:
            reason = "상세 결과 갱신 시간 초과" if isinstance(exc, TimeoutException) else str(exc).split("Stacktrace:")[0].strip()
            record.update({"조회상태": "확인 필요", "_오류": reason})
            output.append(record)
            # An outstanding detail request could arrive during the next click.
            for next_day, next_number, _ in orders[i + 1:]:
                output.append({"의뢰일": next_day, "의뢰번호": next_number, "조회상태": "미조회",
                               "_오류": "앞선 의뢰의 상세 결과를 확인할 수 없어 중단했습니다."})
            break
        output.append(record)
    incomplete_days = {r["의뢰일"] for r in output if r["조회상태"] in {"확인 필요", "미조회"}}
    _format_patient_orders(collected_orders, incomplete_days)
    return output


STIMULATION_TESTS = {"FSH", "LH"}


def _format_patient_orders(orders, incomplete_days):
    """한 환자의 의뢰를 모두 읽은 뒤, 의뢰일별 반복 측정을 일반 결과에서 제외한다."""
    measurements = Counter(
        (record["의뢰일"], item["검사명"])
        for record, items in orders
        for item in items
        if item["검사명"] in STIMULATION_TESTS and item["결과"]
        and item["결과"] != PENDING_RESULT
    )
    repeated_days = {day for (day, _), count in measurements.items() if count >= 2}
    for record, items in orders:
        day = record["의뢰일"]
        note = ""
        if day in repeated_days:
            note = "자극검사 별도 확인"
        elif day in incomplete_days:
            note = "당일 중복 여부 확인 필요"
        record.update(flatten_patient(items, note))


def flatten_patient(items: list[dict], hormone_note: str = "") -> dict:
    collected = defaultdict(list)
    pending = set()
    notes = []
    for item in items:
        name, value = item["검사명"], item["결과"]
        if value == PENDING_RESULT:
            pending.add(name)
            continue
        if name in BLOOD_LIMITS and not _at_limit(name, value, item.get("단위", "")):
            continue
        if name in URINE_TESTS and (not value or re.fullmatch(
                r"negative(?:\s*\(\s*-\s*\))?", value, re.I)):
            continue
        if name == "HbA1c" and not value:
            notes.append("HbA1c NGSP 수치 확인 필요")
        collected[name].append(value or "결과값 없음")

    if hormone_note:
        for name in STIMULATION_TESTS:
            if collected[name]:
                collected[name] = [hormone_note]

    # Hb가 미완이면 완료된 Hct를 별도로 출력하지 않는다.
    show_hct = bool(collected["Hb"])
    if not show_hct:
        collected.pop("Hct", None)
    for name in pending:
        collected[name].append(PENDING_RESULT)

    names = [*BASIC_TESTS, *(name for name in BLOOD_LIMITS if collected[name])]
    if show_hct or "Hct" in pending:
        names.append("Hct")
    names.extend(name for name in URINE_TESTS if collected[name])
    lines = [f"{name} : {' / '.join(collected[name]) or 'X'}" for name in names]
    record = {"검사결과": "\n".join(lines)}
    if notes:
        record.update({"조회상태": "확인 필요", "_오류": "\n".join(notes)})
    return record


def _save_results(path, records):
    wb = Workbook()
    ws = wb.active

    ws.append(RESULT_COLUMNS)
    for chart, name, record in records:
        lines = []
        if record.get("검사결과"):
            lines.append(record["검사결과"])
        status = record.get("조회상태", "")
        if status and status != "조회 완료":
            lines.append(" · ".join(filter(None, [status, record.get("_오류")])))
        ws.append([chart, name, "\n".join(lines)])
    for row in ws.iter_rows():
        for cell in row:
            cell.data_type = "s"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    header_fill = PatternFill(start_color="F2F4F6", end_color="F2F4F6", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="191F28")
    body_font = Font(name="맑은 고딕", size=10, color="191F28")
    thin_border = Border(
        bottom=Side(style="thin", color="E5E8EB"),
        top=Side(style="thin", color="E5E8EB"),
        left=Side(style="thin", color="E5E8EB"),
        right=Side(style="thin", color="E5E8EB"),
    )

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[1].height = 26

    for row_idx in range(2, ws.max_row + 1):
        max_lines = 1
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = thin_border
            val_str = str(cell.value or "")
            line_count = val_str.count("\n") + 1
            if line_count > max_lines:
                max_lines = line_count
            cell.alignment = Alignment(
                horizontal="left" if line_count > 1 else "center",
                vertical="top" if line_count > 1 else "center",
                wrap_text=True,
            )
        line_height = 13.5 if max_lines > 25 else 16
        ws.row_dimensions[row_idx].height = min(409, max(22, max_lines * line_height + 8))

    # 열 너비 자동 조정
    for col in ws.columns:
        col_letter = col[0].column_letter
        max_len = 10
        for cell in col:
            for line in str(cell.value or "").splitlines():
                width = sum(2 if ord(ch) > 127 else 1 for ch in line)
                if width > max_len:
                    max_len = width
        ws.column_dimensions[col_letter].width = min(max_len + 4, 48)

    with NamedTemporaryFile(dir=Path(path).parent, suffix=".xlsx", delete=False) as temp:
        temporary = Path(temp.name)
    try:
        wb.save(temporary)
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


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
    *, days_offset: int = 4,
):
    """
    전체 자동화 프로세스를 순서대로 실행하는 함수.
    """
    log_fn("GC Labs 검사결과 자동 조회를 시작합니다.")

    # [1/4] 명단 읽기
    log_fn("[1/4] 환자 명단 읽는 중...")
    if not isinstance(days_offset, int) or days_offset < 0:
        raise ValueError("조회 기간은 0 이상의 정수여야 합니다.")
    if Path(output_path).exists() and Path(excel_path).samefile(output_path):
        raise ValueError("환자 명단과 다른 결과 파일을 선택해 주세요.")
    if Path(excel_path).suffix.lower() == ".pdf":
        from pdf_roster import read_pdf_roster
        search_date, patients = read_pdf_roster(excel_path)
        col_id, col_name = "차트번호", "수진자명"
        df_customers = pd.DataFrame(patients, columns=[col_id, col_name])
    else:
        search_date, df_customers = read_input_excel(excel_path, col_id, col_name)
    total = len(df_customers)

    if total == 0:
        raise ValueError("엑셀 파일에 유효한 고객(차트번호) 데이터가 없습니다.")

    end_date = (
        datetime.strptime(search_date, "%Y-%m-%d") + timedelta(days=days_offset)
    ).strftime("%Y-%m-%d")

    log_fn(f"조회 기간: {search_date} ~ {end_date} (총 {total}명)")

    # [2/4] 브라우저 시작 & 로그인
    log_fn("[2/4] 브라우저 시작 및 로그인 중...")
    if stop_flag and stop_flag():
        log_fn("처리 전 중단했습니다.")
        return None
    driver = setup_driver(headless=False)
    all_flat = []

    try:
        login(driver, user_id, password, log_fn)

        for i, (_, row) in enumerate(df_customers.iterrows()):
            if stop_flag and stop_flag():
                log_fn("⛔ 사용자 중단 요청으로 조회를 종료합니다.")
                break

            pid = str(row[col_id]).strip()
            name = str(row[col_name]).strip()
            log_fn(f"[{i + 1}/{total}] {name} ({pid})")

            try:
                # Each patient starts with a fresh document and detail panel.
                driver.get(URL_MAIN)
                records = search_patient(driver, search_date, end_date, pid.zfill(5), log_fn)
                if not records:
                    records = [{"조회상태": "의뢰 없음"}]
            except (ValueError, WebDriverException) as exc:
                records = [{"조회상태": "확인 필요", "_오류": str(exc).split("Stacktrace:")[0]}]

            for record in records:
                all_flat.append((pid, name, record))
                log_fn(f"  {record['조회상태']} {record.get('_오류', '')}".rstrip())
            if progress_fn:
                progress_fn(i + 1, total)
    finally:
        try:
            driver.quit()
        except WebDriverException:
            log_fn("브라우저 종료 상태를 확인하지 못했습니다.")

    if not all_flat:
        log_fn("처리 전 중단했습니다.")
        return None
    _save_results(output_path, all_flat)
    warnings = sum(row["조회상태"] in {"확인 필요", "미조회"} for _, _, row in all_flat)
    log_fn(f"저장 완료 · 확인이 필요한 행 {warnings}건")
    return output_path
