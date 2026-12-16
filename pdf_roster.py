"""녹십자 조회용 '검사 완료 환자 List' 텍스트 PDF 입력."""

from datetime import date
import re

import pdfplumber
from pdfplumber.utils.exceptions import PdfminerException


HEADER = re.compile(r"차트번호수[진신]자명주민등록번호진료실구분수납")
ROW = re.compile(
    r"(?<![0-9])([0-9]+)\s+([0-9]+)\s+([가-힣A-Za-z·.' -]+?)\s*"
    r"[0-9]{6}\s*[-–]\s*[0-9*]{1,7}\s*진료실(?P<room_c>\s*[Cc])?(?=\s|외래|$)"
)
ID_MARKER = re.compile(r"(?<![0-9])[0-9]{6}\s*[-–]\s*[0-9*]")


def parse_pages(pages):
    """첫 페이지 검사일로 명단을 합치고 페이지별 환자 순번을 검증한다."""
    patients = []
    total_rows = 0
    day = None
    for page_number, text in enumerate(pages, 1):
        location = f"PDF {page_number}쪽"
        if not text.strip():
            raise ValueError(f"{location}에서 글자를 읽지 못했습니다. 텍스트형 PDF를 선택해 주세요.")
        # 공백이 가변적인 제목·열 이름과 달리 명단의 숫자 사이 공백은 보존한다.
        compact = re.sub(r"\s+", "", text)
        header = HEADER.search(compact)
        if page_number == 1 and not header:
            raise ValueError(f"{location}에서 검사 완료 환자 명단의 열 제목을 찾지 못했습니다.")

        # 이어지는 페이지는 날짜나 열 제목 없이 환자 행으로 시작할 수 있다.
        # 하단 출력 시각을 검사일로 잘못 읽지 않도록 머리글에서만 날짜를 찾는다.
        body = text
        if header:
            dates = re.findall(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", compact[:header.start()])
            if len(dates) > 1 or (page_number == 1 and not dates):
                raise ValueError(f"{location} 제목 아래의 검사일을 확인해 주세요.")
            if dates:
                current = date.fromisoformat(dates[0])
                if day is not None and day != current:
                    raise ValueError(f"{location}의 검사일이 첫 페이지와 다릅니다.")
                day = current
            body = re.split(r"구\s*분\s*수\s*납", text, maxsplit=1)[1]

        rows = list(ROW.finditer(body))
        if not rows or len(rows) != len(ID_MARKER.findall(body)):
            raise ValueError(f"{location}의 차트번호, 수진자명, 진료실을 확인해 주세요.")
        first = int(rows[0][1])
        if first not in (1, total_rows + 1):
            raise ValueError(f"{location}의 첫 순번을 확인해 주세요.")
        for expected, row in enumerate(rows, first):
            if int(row[1]) != expected or not row[3].strip():
                raise ValueError(f"{location}의 {expected}번 환자 행을 확인해 주세요.")
            if not row["room_c"]:
                patients.append((row[2], row[3].strip()))
        # 다음 페이지 순번에는 제외된 진료실C 행도 포함된다.
        total_rows += len(rows)
    if total_rows and not patients:
        raise ValueError("명단 전체가 진료실C 환자여서 조회할 대상이 없습니다.")
    if not patients:
        raise ValueError("PDF 명단에 환자가 없습니다.")
    return day.isoformat(), patients


def read_pdf_roster(path):
    try:
        with pdfplumber.open(path) as pdf:
            return parse_pages(page.extract_text(x_tolerance=1.5) for page in pdf.pages)
    except PdfminerException as exc:
        raise ValueError("PDF를 읽지 못했습니다. 파일의 암호 잠금이나 손상 여부를 확인해 주세요.") from exc
