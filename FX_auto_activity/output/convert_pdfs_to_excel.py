from pathlib import Path
import re
from datetime import datetime

import pandas as pd
import pdfplumber

from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
PDF_BASE_DIR = BASE_DIR / "incoming_pdfs"
OUTPUT_DIR = BASE_DIR / "output"


MONTH_MAP = {
    "JAN": "01",
    "FEB": "02",
    "MAR": "03",
    "APR": "04",
    "MAY": "05",
    "JUN": "06",
    "JUL": "07",
    "AUG": "08",
    "SEP": "09",
    "OCT": "10",
    "NOV": "11",
    "DEC": "12",
}


def get_year_from_path(pdf_path):
    text = str(pdf_path)

    match = re.search(r"(20\d{2})", text)
    if match:
        return match.group(1)

    return str(datetime.now().year)


def parse_date_text(date_text, pdf_path):
    """
    PDF 오른쪽 상단 DATE 주변 텍스트에서 날짜를 찾습니다.

    지원 예시:
    DATE 22JUN
    DATE: 22JUN
    22JUN
    22 JUN
    22JUN2026
    22 JUN 2026
    2026-06-22
    2026.06.22
    2026/06/22
    """
    if not date_text:
        return None

    text = date_text.upper()
    year_from_path = get_year_from_path(pdf_path)

    # 2026-06-22 / 2026.06.22 / 2026/06/22
    match = re.search(r"(20\d{2})[-./](\d{1,2})[-./](\d{1,2})", text)
    if match:
        year = match.group(1)
        month = int(match.group(2))
        day = int(match.group(3))
        return f"{year}-{month:02d}-{day:02d}"

    # 22JUN2026 / 22 JUN 2026
    match = re.search(r"\b(\d{1,2})\s*([A-Z]{3})\s*(20\d{2})\b", text)
    if match:
        day = int(match.group(1))
        month_text = match.group(2)
        year = match.group(3)

        if month_text in MONTH_MAP:
            return f"{year}-{MONTH_MAP[month_text]}-{day:02d}"

    # DATE 22JUN / 22JUN / 22 JUN
    match = re.search(r"\b(\d{1,2})\s*([A-Z]{3})\b", text)
    if match:
        day = int(match.group(1))
        month_text = match.group(2)

        if month_text in MONTH_MAP:
            return f"{year_from_path}-{MONTH_MAP[month_text]}-{day:02d}"

    return None


def extract_pdf_date(pdf_path):
    """
    PDF 1페이지 오른쪽 상단 영역에서 DATE 값을 추출합니다.
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                return None, ""

            page = pdf.pages[0]
            width = page.width
            height = page.height

            crop_box = (
                width * 0.55,
                0,
                width,
                height * 0.25
            )

            cropped = page.crop(crop_box)
            top_right_text = cropped.extract_text() or ""

            parsed_date = parse_date_text(top_right_text, pdf_path)

            if not parsed_date:
                full_text = page.extract_text() or ""
                parsed_date = parse_date_text(full_text, pdf_path)

            return parsed_date, top_right_text

    except Exception as e:
        return None, f"DATE 추출 오류: {e}"


def get_year_month(pdf_date):
    if not pdf_date:
        return "UNKNOWN_MONTH"

    try:
        dt = pd.to_datetime(pdf_date)
        return dt.strftime("%Y-%m")
    except Exception:
        return "UNKNOWN_MONTH"


def normalize_table(table):
    cleaned_rows = []

    for row in table:
        if not row:
            continue

        cleaned_row = []

        for cell in row:
            if cell is None:
                cleaned_row.append("")
            else:
                cleaned_row.append(str(cell).strip())

        if any(value for value in cleaned_row):
            cleaned_rows.append(cleaned_row)

    if not cleaned_rows:
        return []

    max_cols = max(len(row) for row in cleaned_rows)

    normalized_rows = []

    for row in cleaned_rows:
        row = row + [""] * (max_cols - len(row))
        normalized_rows.append(row)

    return normalized_rows


def extract_tables_from_pdf(pdf_path, pdf_date, year_month):
    all_rows = []

    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page_no, page in enumerate(pdf.pages, start=1):
                tables = page.extract_tables()

                for table_no, table in enumerate(tables, start=1):
                    rows = normalize_table(table)

                    for row_index, row in enumerate(rows, start=1):
                        row_data = {
                            "PDF_DATE": pdf_date,
                            "YEAR_MONTH": year_month,
                            "source_folder": pdf_path.parent.name,
                            "source_file": pdf_path.name,
                            "page": page_no,
                            "table_no": table_no,
                            "row_no": row_index,
                        }

                        for col_index, value in enumerate(row, start=1):
                            row_data[f"col_{col_index}"] = value

                        all_rows.append(row_data)

    except Exception as e:
        all_rows.append({
            "PDF_DATE": pdf_date,
            "YEAR_MONTH": year_month,
            "source_folder": pdf_path.parent.name,
            "source_file": pdf_path.name,
            "page": "",
            "table_no": "",
            "row_no": "",
            "error": str(e)
        })

    return all_rows


def extract_visual_lines_from_page(page, y_tolerance=3):
    """
    PDF 내부 저장 순서가 아니라,
    화면상 위치 기준으로 위 → 아래, 왼쪽 → 오른쪽 순서로 줄을 재구성합니다.
    """
    words = page.extract_words(
        x_tolerance=2,
        y_tolerance=3,
        use_text_flow=False,
        keep_blank_chars=False
    )

    if not words:
        return []

    # 먼저 top 기준 위→아래, 같은 줄에서는 x0 기준 왼쪽→오른쪽
    words = sorted(
        words,
        key=lambda w: (round(float(w["top"]), 1), float(w["x0"]))
    )

    lines = []
    current_words = []
    current_top = None

    for word in words:
        word_top = float(word["top"])

        if current_top is None:
            current_top = word_top
            current_words = [word]
            continue

        if abs(word_top - current_top) <= y_tolerance:
            current_words.append(word)
        else:
            current_words = sorted(current_words, key=lambda w: float(w["x0"]))
            line_text = " ".join(w["text"] for w in current_words).strip()

            if line_text:
                lines.append({
                    "visual_top": current_top,
                    "text": line_text
                })

            current_top = word_top
            current_words = [word]

    if current_words:
        current_words = sorted(current_words, key=lambda w: float(w["x0"]))
        line_text = " ".join(w["text"] for w in current_words).strip()

        if line_text:
            lines.append({
                "visual_top": current_top,
                "text": line_text
            })

    return lines


def extract_text_lines_from_pdf(pdf_path, pdf_date, year_month):
    """
    PDF 텍스트를 화면 좌표 기준으로 추출합니다.
    기존 page.extract_text().splitlines()보다 표 PDF 순서가 안정적입니다.
    """
    text_rows = []

    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page_no, page in enumerate(pdf.pages, start=1):
                visual_lines = extract_visual_lines_from_page(page)

                for line_no, item in enumerate(visual_lines, start=1):
                    line = item["text"].strip()

                    if not line:
                        continue

                    text_rows.append({
                        "PDF_DATE": pdf_date,
                        "YEAR_MONTH": year_month,
                        "source_folder": pdf_path.parent.name,
                        "source_file": pdf_path.name,
                        "page": page_no,
                        "line_no": line_no,
                        "visual_top": item["visual_top"],
                        "text": line
                    })

    except Exception as e:
        text_rows.append({
            "PDF_DATE": pdf_date,
            "YEAR_MONTH": year_month,
            "source_folder": pdf_path.parent.name,
            "source_file": pdf_path.name,
            "page": "",
            "line_no": "",
            "visual_top": "",
            "text": "",
            "error": str(e)
        })

    return text_rows

def sort_dataframe_by_pdf_date(df):
    if df.empty or "PDF_DATE" not in df.columns:
        return df

    df["_sort_date"] = pd.to_datetime(df["PDF_DATE"], errors="coerce")

    sort_columns = ["_sort_date"]

    if "source_file" in df.columns:
        sort_columns.append("source_file")

    if "page" in df.columns:
        sort_columns.append("page")

    if "row_no" in df.columns:
        sort_columns.append("row_no")

    if "line_no" in df.columns:
        sort_columns.append("line_no")

    df = df.sort_values(
        by=sort_columns,
        ascending=True,
        na_position="last"
    )

    df = df.drop(columns=["_sort_date"])

    return df

def clean_text(value):
    if pd.isna(value):
        return ""

    return str(value).replace("\n", " ").strip()

def normalize_for_match(value):
    text = clean_text(value).upper()
    return re.sub(r"[^A-Z0-9]", "", text)


def get_row_text(row, max_col=10):
    values = []

    for i in range(1, max_col + 1):
        col_name = f"col_{i}"

        if col_name in row:
            values.append(clean_text(row.get(col_name, "")))

    return " ".join(values).strip()

def extract_crew_names_from_line(line):
    """
    한 줄에서 CAPT / F/O / RF/O / RFO 뒤의 이름만 추출합니다.

    예:
    FX 5163-23 CAPT : W. POWELL JR SPOT-SHERATON ETA 05:10 L
    -> W. POWELL JR

    /N873FD F/O : E. OLSON
    -> E. OLSON
    """
    text = clean_text(line).upper()

    role_name_pattern = re.compile(
        r"\b(?:CAPT|RF/O|RFO|F/O|FO|S/O|SO)\s*:?\s*"
        r"([A-Z]\.\s*(?:[A-Z]\.?\s+)?[A-Z][A-Z'’.\-]*(?:\s+(?:JR|SR|III|IV|II))?)",
        re.IGNORECASE
    )

    names = []

    for match in role_name_pattern.finditer(text):
        name = match.group(1)

        name = re.sub(r"\s+", " ", name).strip()
        name = name.replace(" MR", "").replace(" MRS", "").replace(" MS", "")

        if name:
            names.append(name.upper())

    return names


def detect_new_flight_from_line(line):
    """
    한 줄이 새로운 편명 시작인지 판단합니다.

    PAX 예:
    PAX UA805 T1-GRAND HYATT ETA 04:20 L
    -> UA805

    FX 예:
    FX 5163-23 CAPT : W. POWELL JR ...
    -> FX5163

    FX 이어지는 새 그룹 예:
    5163-23 CAPT : M. BARKER ...
    -> FX5163
    """
    text = clean_text(line).upper()
    compact = re.sub(r"[^A-Z0-9]", "", text)

    # -----------------------------
    # PAX 계열
    # PAX, PAXIN, PAX-IN, PAX OUT 등 모두 대응
    # -----------------------------
    if "PAX" in compact:
        match = re.search(r"\b([A-Z]{2,3}\d{2,5}[A-Z]?)\b", text)

        if match:
            flight = match.group(1)

            if not flight.startswith("PAX"):
                return flight

    # -----------------------------
    # FX로 시작하는 행
    # 예: FX 5163-23
    # -----------------------------
    match = re.match(r"^\s*FX\s+(\d{3,5})-\d{1,3}\b", text)

    if match:
        return f"FX{match.group(1)}"

    # -----------------------------
    # FX 블록 안에서 FX 글자 없이 이어지는 새 행
    # 예: 5163-23 CAPT : M. BARKER
    # -----------------------------
    match = re.match(r"^\s*(\d{3,5})-\d{1,3}\b", text)

    if match:
        return f"FX{match.group(1)}"

    return None

def extract_route_raw_from_line(line):
    """
    RAW_FLIGHT_LINE에서 루트 원문만 추출합니다.

    예:
    FX 5163-23 CAPT : W. POWELL JR SPOT-SHERATON ETA 05:10 L
    -> SPOT-SHERATON

    PAX KE706 T2-SHERATON ETA 11:45 L
    -> T2-SHERATON

    5231-24 CAPT : G. PISIO GRAND HYATT-SPOT ETD 22:30 L
    -> GRAND HYATT-SPOT
    """
    text = clean_text(line).upper()
    text = re.sub(r"\s+", " ", text)

    place_pattern = r"(?:GRAND\s+HYATT|ICN\s+HYATT|SHERATON|T1|T2|SPOT|RAMP|여객)"

    route_pattern = re.compile(
        rf"({place_pattern})\s*-\s*({place_pattern})",
        re.IGNORECASE
    )

    match = route_pattern.search(text)

    if not match:
        return ""

    left = re.sub(r"\s+", " ", match.group(1).strip().upper())
    right = re.sub(r"\s+", " ", match.group(2).strip().upper())

    return f"{left}-{right}"

def is_noise_line(line):
    """
    주석/하단 업무계획/헤더성 문장은 승무원 그룹에 넣지 않습니다.
    """
    text = clean_text(line).upper()

    noise_starts = [
        "P :",
        "S :",
        "T :",
        "NOTE",
        "DAILY WORK PLAN",
        "CIQ ACTIVITY",
        "REMARKS",
        "FLT NBR",
        "CREW LIST",
        "ALERT",
        "PICK-UP",
        "RESER",
        "RESERVATION",
        "G/T",
        "D3 DATE",
        "DATE :"
    ]

    return any(text.startswith(keyword) for keyword in noise_starts)

def extract_flight_no_from_row(row):
    col_1 = clean_text(row.get("col_1", ""))
    col_2 = clean_text(row.get("col_2", ""))

    row_text = get_row_text(row, max_col=10)
    row_text_upper = row_text.upper()

    col_1_normalized = normalize_for_match(col_1)
    row_normalized = normalize_for_match(row_text)

    # PAX 계열
    pax_keywords = [
        "PAXIN",
        "PAXOUT",
        "PAXIOUT"
    ]

    is_pax_row = any(keyword in row_normalized for keyword in pax_keywords)

    if is_pax_row:
        match = re.search(r"\b([A-Z]{2,3}\d{2,5}[A-Z]?)\b", col_2.upper())

        if match:
            return match.group(1)

        match = re.search(r"\b([A-Z]{2,3}\d{2,5}[A-Z]?)\b", row_text_upper)

        if match:
            flight = match.group(1)

            if not flight.startswith("PAX"):
                return flight

    # FX 계열
    is_fx_row = "FX" in col_1_normalized or row_normalized.startswith("FX")

    if is_fx_row:
        match = re.search(r"\b(\d{3,5})-\d{1,3}\b", col_2.upper())

        if match:
            return f"FX{match.group(1)}"

        match = re.search(r"\b(\d{3,5})-\d{1,3}\b", row_text_upper)

        if match:
            return f"FX{match.group(1)}"

    return None


def extract_crew_names_from_cells(*values):
    """
    col_3, col_4 등에서 승무원 이름 추출

    처리 예시:
    CAPT: R. CARRASCO :K. DEGRYSE / J. PINKSTON / T. BOLAN :A. MCRAE MR / 30L

    결과:
    R. CARRASCO
    K. DEGRYSE
    J. PINKSTON
    T. BOLAN
    A. MCRAE
    """
    names = []

    role_pattern = re.compile(
        r"\b(CAPT|RF/O|RFO|F/O|FO|CAPTAIN|FIRST OFFICER|S/O|SO|C/O|CO)\b",
        re.IGNORECASE
    )

    for value in values:
        text = clean_text(value)

        if not text:
            continue

        # 역할명 제거
        text = role_pattern.sub("", text)

        # 30L, 120L, 0830L 같은 시간/표시값 제거
        text = re.sub(r"\b\d{1,4}L\b", " ", text, flags=re.IGNORECASE)

        # 07:30, 18:45 같은 시간 제거
        text = re.sub(r"\b\d{1,2}:\d{2}\b", " ", text)

        # MR / MRS / MS 같은 호칭 제거
        text = re.sub(r"\b(MR|MRS|MS)\b", " ", text, flags=re.IGNORECASE)

        # ":"도 이름 구분자로 처리
        text = text.replace(":", "/")

        # 줄바꿈도 이름 구분자로 처리
        text = text.replace("\n", "/")

        # 여러 구분자 정리
        parts = re.split(r"/+", text)

        for part in parts:
            name = part.strip()

            if not name:
                continue

            # 불필요한 기호 제거
            name = re.sub(r"[^A-Za-z.\-\s]", " ", name)

            # 공백 정리
            name = re.sub(r"\s+", " ", name).strip()

            if not name:
                continue

            # 너무 짧은 값 제외
            if len(name) < 3:
                continue

            # 이름 형태가 아닌 값 제외
            # 예: 단순 숫자, L, 공백 등
            if not re.search(r"[A-Za-z]", name):
                continue

            names.append(name.upper())

    return names

def deduplicate_keep_order(values):
    seen = set()
    result = []

    for value in values:
        key = value.strip().upper()

        if not key:
            continue

        if key in seen:
            continue

        seen.add(key)
        result.append(value.strip())

    return result

def sort_text_lines_by_visual_position(df):
    """
    PDF 내부 저장 순서가 아니라,
    화면상 위 → 아래 순서로 TEXT_LINES를 정렬합니다.
    """
    if df.empty:
        return df

    df = df.copy()

    df["_sort_date"] = pd.to_datetime(df["PDF_DATE"], errors="coerce")

    if "visual_top" in df.columns:
        df["visual_top"] = pd.to_numeric(df["visual_top"], errors="coerce")
    else:
        df["visual_top"] = None

    if "page" in df.columns:
        df["page"] = pd.to_numeric(df["page"], errors="coerce")

    if "line_no" in df.columns:
        df["line_no"] = pd.to_numeric(df["line_no"], errors="coerce")

    sort_cols = ["_sort_date", "source_file", "page", "visual_top", "line_no"]

    df = df.sort_values(
        by=sort_cols,
        ascending=True,
        na_position="last",
        kind="mergesort"
    )

    df = df.drop(columns=["_sort_date"])

    return df
def sort_processed_crew_dataframe(df):
    """
    PROCESSED_CREW 시트를 PDF 화면 순서대로 정렬합니다.
    기준:
    PDF_DATE → SOURCE_FILE → PAGE → START_TOP → START_LINE → PDF_ORDER
    """
    if df.empty or "PDF_DATE" not in df.columns:
        return df

    df = df.copy()

    df["_sort_date"] = pd.to_datetime(df["PDF_DATE"], errors="coerce")

    if "PAGE" in df.columns:
        df["PAGE"] = pd.to_numeric(df["PAGE"], errors="coerce")

    if "START_TOP" in df.columns:
        df["START_TOP"] = pd.to_numeric(df["START_TOP"], errors="coerce")

    if "START_LINE" in df.columns:
        df["START_LINE"] = pd.to_numeric(df["START_LINE"], errors="coerce")

    if "PDF_ORDER" in df.columns:
        df["PDF_ORDER"] = pd.to_numeric(df["PDF_ORDER"], errors="coerce")

    sort_cols = ["_sort_date"]

    for col in ["SOURCE_FILE", "PAGE", "START_TOP", "START_LINE", "PDF_ORDER"]:
        if col in df.columns:
            sort_cols.append(col)

    df = df.sort_values(
        by=sort_cols,
        ascending=True,
        na_position="last",
        kind="mergesort"
    )

    df = df.drop(columns=["_sort_date"])

    return df

def build_processed_crew_sheet_from_text(df_text):
    """
    TEXT_LINES_SORTED 기준으로 편명별 승무원 데이터를 생성합니다.

    핵심:
    - 같은 FX5163이라도 새 편명 행이 나오면 새 그룹으로 분리
    - PAX가 들어간 줄이면 PAX-IN/PAXOUT 구분과 상관없이 편명 인식
    - SPOT-SHERATON / ETA / DISPO 같은 값은 이름으로 들어가지 않음
    """
    if df_text.empty:
        return pd.DataFrame()

    for col in ["PDF_DATE", "YEAR_MONTH", "source_file", "source_folder", "page", "line_no", "visual_top", "text"]:
        if col not in df_text.columns:
            df_text[col] = ""
    
    df = df_text.copy()
    
    df = sort_text_lines_by_visual_position(df)

    groups = []
    current_group = None
    last_doc_key = None
    group_seq_by_doc = {}

    for _, row in df.iterrows():
        pdf_date = row.get("PDF_DATE", "")
        year_month = row.get("YEAR_MONTH", "")
        source_file = row.get("source_file", "")
        source_folder = row.get("source_folder", "")
        line = clean_text(row.get("text", ""))

        if not line:
            continue

        doc_key = (str(pdf_date), str(source_file))

        # 새 PDF 파일로 넘어가면 current_group 초기화
        if doc_key != last_doc_key:
            current_group = None
            last_doc_key = doc_key

            if doc_key not in group_seq_by_doc:
                group_seq_by_doc[doc_key] = 0

        if is_noise_line(line):
            continue

        flight_no = detect_new_flight_from_line(line)
        names = extract_crew_names_from_line(line)

        # 새 편명 행이면, 같은 편명이어도 무조건 새 그룹 생성
        if flight_no:
            group_seq_by_doc[doc_key] += 1
            group_seq = group_seq_by_doc[doc_key]

            route_raw = extract_route_raw_from_line(line)

            current_group = {
                "PDF_DATE": pdf_date,
                "YEAR_MONTH": year_month,
                "PDF_ORDER": group_seq,
                "PAGE": row.get("page", ""),
                "START_LINE": row.get("line_no", ""),
                "START_TOP": row.get("visual_top", ""),
                "FLIGHT_NO": flight_no,
                "CREW_NAMES_LIST": [],
                "ROUTE_RAW": route_raw,
                "RAW_FLIGHT_LINE": line,
                "SOURCE_FILE": source_file,
                "SOURCE_FOLDER": source_folder
            }

            if names:
                current_group["CREW_NAMES_LIST"].extend(names)

            groups.append(current_group)
            continue

        # 편명 행이 아니면 직전 그룹에 승무원 이름 추가
        if current_group and names:
            current_group["CREW_NAMES_LIST"].extend(names)

    result_rows = []

    for group in groups:
        unique_names = deduplicate_keep_order(group["CREW_NAMES_LIST"])

        # 이름이 없는 그룹은 제외
        if not unique_names:
            continue

        result_rows.append({
            "PDF_DATE": group["PDF_DATE"],
            "YEAR_MONTH": group["YEAR_MONTH"],
            "PDF_ORDER": group["PDF_ORDER"],
            "PAGE": group["PAGE"],
            "START_LINE": group["START_LINE"],
            "START_TOP": group.get("START_TOP", ""),
            "FLIGHT_NO": group["FLIGHT_NO"],
            "CREW_NAMES": " / ".join(unique_names),
            "CREW_COUNT": len(unique_names),
            "ROUTE_RAW": group.get("ROUTE_RAW", ""),
            "RAW_FLIGHT_LINE": group["RAW_FLIGHT_LINE"],
            "SOURCE_FILE": group["SOURCE_FILE"],
            "SOURCE_FOLDER": group["SOURCE_FOLDER"]
        })
        
    result_df = pd.DataFrame(result_rows)

    if result_df.empty:
        return result_df

    # 여기부터 컬럼 순서 정리
    preferred_columns = [
        "PDF_DATE",
        "FLIGHT_NO",
        "CREW_NAMES",
        "ROUTE_RAW",
        "CREW_COUNT",

        "YEAR_MONTH",
        "PDF_ORDER",
        "PAGE",
        "START_LINE",
        "START_TOP",
        "RAW_FLIGHT_LINE",
        "SOURCE_FILE",
        "SOURCE_FOLDER"
    ]

    existing_columns = [col for col in preferred_columns if col in result_df.columns]
    remaining_columns = [col for col in result_df.columns if col not in existing_columns]

    result_df = result_df[existing_columns + remaining_columns]
    # 여기까지 컬럼 순서 정리

    result_df = sort_processed_crew_dataframe(result_df)

    return result_df

def style_excel_file(excel_path):
    """
    엑셀 파일 안에서 PDF_DATE 컬럼을 하이라이트하고,
    헤더/필터/열 너비/테두리를 정리합니다.
    """
    wb = load_workbook(excel_path)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    date_fill = PatternFill("solid", fgColor="FFF2CC")
    date_font = Font(color="9C6500", bold=True)

    thin_gray = Side(style="thin", color="D9E2F3")
    border = Border(
        left=thin_gray,
        right=thin_gray,
        top=thin_gray,
        bottom=thin_gray
    )

    for ws in wb.worksheets:
        if ws.max_row < 1:
            continue

        ws.freeze_panes = "A2"

        # 헤더 스타일
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        # PDF_DATE 컬럼 찾기
        pdf_date_col = None
        year_month_col = None

        for col_idx in range(1, ws.max_column + 1):
            header_value = ws.cell(row=1, column=col_idx).value

            if header_value == "PDF_DATE":
                pdf_date_col = col_idx

            if header_value == "YEAR_MONTH":
                year_month_col = col_idx

        # 전체 셀 기본 스타일
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center")

        # PDF_DATE 컬럼 하이라이트
        if pdf_date_col:
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=pdf_date_col)
                cell.fill = date_fill
                cell.font = date_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

        # YEAR_MONTH 컬럼은 가운데 정렬
        if year_month_col:
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=year_month_col)
                cell.alignment = Alignment(horizontal="center", vertical="center")

        # 날짜가 바뀌는 첫 행에 구분선 추가
        if pdf_date_col and ws.max_row >= 3:
            thick_side = Side(style="medium", color="806000")

            previous_date = ws.cell(row=2, column=pdf_date_col).value

            for row_idx in range(3, ws.max_row + 1):
                current_date = ws.cell(row=row_idx, column=pdf_date_col).value

                if current_date != previous_date:
                    for col_idx in range(1, ws.max_column + 1):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        cell.border = Border(
                            left=thin_gray,
                            right=thin_gray,
                            top=thick_side,
                            bottom=thin_gray
                        )

                previous_date = current_date

        # 필터
        ws.auto_filter.ref = ws.dimensions

        # 열 너비 자동 조정
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_length = 0

            for row_idx in range(1, min(ws.max_row, 200) + 1):
                value = ws.cell(row=row_idx, column=col_idx).value

                if value is None:
                    continue

                max_length = max(max_length, len(str(value)))

            adjusted_width = min(max(max_length + 2, 10), 45)
            ws.column_dimensions[col_letter].width = adjusted_width

        # 행 높이
        ws.row_dimensions[1].height = 22

    wb.save(excel_path)


def write_monthly_excel_files(df_tables, df_text, df_log):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if df_log.empty:
        print("저장할 데이터가 없습니다.")
        return

    # 편명별 승무원 정리 데이터 생성
    df_processed_crew = build_processed_crew_sheet_from_text(df_text)

    month_values = sorted(df_log["YEAR_MONTH"].dropna().unique())

    for year_month in month_values:
        if year_month == "UNKNOWN_MONTH":
            output_file = OUTPUT_DIR / "pdf_data_UNKNOWN_MONTH.xlsx"
        else:
            output_file = OUTPUT_DIR / f"pdf_data_{year_month}.xlsx"

        month_tables = df_tables[df_tables["YEAR_MONTH"] == year_month].copy() if not df_tables.empty else pd.DataFrame()
        month_text = df_text[df_text["YEAR_MONTH"] == year_month].copy() if not df_text.empty else pd.DataFrame()
        month_log = df_log[df_log["YEAR_MONTH"] == year_month].copy() if not df_log.empty else pd.DataFrame()

        if not df_processed_crew.empty:
            month_processed_crew = df_processed_crew[
                df_processed_crew["YEAR_MONTH"] == year_month
            ].copy()
        else:
            month_processed_crew = pd.DataFrame()

        month_tables = sort_dataframe_by_pdf_date(month_tables)
        month_text = sort_dataframe_by_pdf_date(month_text)
        month_log = sort_dataframe_by_pdf_date(month_log)
        month_processed_crew = sort_processed_crew_dataframe(month_processed_crew)
        
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            month_processed_crew.to_excel(writer, sheet_name="PROCESSED_CREW", index=False)
            month_tables.to_excel(writer, sheet_name="TABLE_DATA_SORTED", index=False)
            month_text.to_excel(writer, sheet_name="TEXT_LINES_SORTED", index=False)
            month_log.to_excel(writer, sheet_name="LOG", index=False)

        style_excel_file(output_file)

        print(f"월별 엑셀 생성 완료: {output_file}")
        

def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    pdf_files = sorted(PDF_BASE_DIR.rglob("*.pdf"))

    if not pdf_files:
        print("변환할 PDF 파일이 없습니다.")
        return

    print(f"PDF 파일 수: {len(pdf_files)}")

    table_rows = []
    text_rows = []
    log_rows = []

    for pdf_path in pdf_files:
        print(f"처리 중: {pdf_path}")

        pdf_date, date_raw_text = extract_pdf_date(pdf_path)
        year_month = get_year_month(pdf_date)

        if not pdf_date:
            print(f"DATE 추출 실패: {pdf_path.name}")
        else:
            print(f"DATE 추출 성공: {pdf_date}")

        extracted_tables = extract_tables_from_pdf(pdf_path, pdf_date, year_month)
        extracted_texts = extract_text_lines_from_pdf(pdf_path, pdf_date, year_month)

        table_rows.extend(extracted_tables)
        text_rows.extend(extracted_texts)

        log_rows.append({
            "PDF_DATE": pdf_date,
            "YEAR_MONTH": year_month,
            "source_folder": pdf_path.parent.name,
            "source_file": pdf_path.name,
            "date_raw_text_top_right": date_raw_text,
            "table_rows": len(extracted_tables),
            "text_lines": len(extracted_texts)
        })

    df_tables = pd.DataFrame(table_rows)
    df_text = pd.DataFrame(text_rows)
    df_log = pd.DataFrame(log_rows)

    write_monthly_excel_files(df_tables, df_text, df_log)

    print("전체 월별 엑셀 변환 완료")


if __name__ == "__main__":
    main()