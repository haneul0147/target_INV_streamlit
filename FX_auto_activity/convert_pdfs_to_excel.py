from datetime import datetime
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import pdfplumber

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
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                return None, ""

            page = pdf.pages[0]
            width = page.width
            height = page.height

            crop_box = (width * 0.55, 0, width, height * 0.25)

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
            "error": str(e),
        })

    return all_rows


def extract_visual_lines_from_page(page, y_tolerance=3):
    words = page.extract_words(
        x_tolerance=2,
        y_tolerance=3,
        use_text_flow=False,
        keep_blank_chars=False,
    )

    if not words:
        return []

    words = sorted(
        words, key=lambda w: (round(float(w["top"]), 1), float(w["x0"]))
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
                lines.append(
                    {"visual_top": current_top, "text": line_text}
                )

            current_top = word_top
            current_words = [word]

    if current_words:
        current_words = sorted(current_words, key=lambda w: float(w["x0"]))
        line_text = " ".join(w["text"] for w in current_words).strip()

        if line_text:
            lines.append({"visual_top": current_top, "text": line_text})

    return lines


def extract_text_lines_from_pdf(pdf_path, pdf_date, year_month):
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
                        "text": line,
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
            "error": str(e),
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

    df = df.sort_values(by=sort_columns, ascending=True, na_position="last")
    df = df.drop(columns=["_sort_date"])
    return df


def clean_text(value):
    if pd.isna(value):
        return ""
    return str(value).replace("\n", " ").strip()


def extract_crew_names_from_line(line):
    text = clean_text(line).upper()

    role_name_pattern = re.compile(
        r"\b(?:"
        r"RCAPT|"
        r"CAPT|CPT|"
        r"RF/O|RFO|"
        r"F/O|FO|"
        r"FR/P|FRP|"
        r"S/O|SO|"
        r"CKAIR|CK\s*AIR|"
        r"DHD"
        r")\s*:?\s*"
        r"([A-Z]\.\s*[A-Z][A-Z'’\-]+)",
        re.IGNORECASE,
    )

    names = []

    for match in role_name_pattern.finditer(text):
        name = match.group(1)
        name = re.sub(r"\s+", " ", name).strip()
        name = re.sub(r"\s+(?:MR|MRS|MS)$", "", name)

        if name:
            names.append(name.upper())

    return names


def detect_new_flight_from_line(line):
    text = clean_text(line).upper()
    compact = re.sub(r"[^A-Z0-9]", "", text)

    if "PAX" in compact:
        match = re.search(r"\b([A-Z]{2,3}\d{2,5}[A-Z]?)\b", text)
        if match:
            flight = match.group(1)
            if not flight.startswith("PAX"):
                return flight

    match = re.match(r"^\s*FX\s+(\d{3,5})-\d{1,3}\b", text)
    if match:
        return f"FX{match.group(1)}"

    match = re.match(r"^\s*(\d{3,5})-\d{1,3}\b", text)
    if match:
        return f"FX{match.group(1)}"

    return None


def extract_route_raw_from_line(line):
    text = clean_text(line).upper()
    text = re.sub(r"\s+", " ", text)
    place_pattern = (
        r"(?:GRAND\s*HYATT|ICN\s*HYATT|SHERATON|T1|T2|SPOT|RAMP|여객|어래)"
    )
    route_pattern = re.compile(
        rf"({place_pattern})\s*-\s*({place_pattern})", re.IGNORECASE
    )

    match = route_pattern.search(text)
    if not match:
        return ""

    left = re.sub(r"\s+", " ", match.group(1).strip().upper())
    right = re.sub(r"\s+", " ", match.group(2).strip().upper())

    # '어래' 오인식 문자 보정
    left = "여객" if left == "어래" else left
    right = "여객" if right == "어래" else right

    return f"{left}-{right}"


def is_noise_line(line):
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
        "DATE :",
    ]
    return any(text.startswith(keyword) for keyword in noise_starts)


def deduplicate_keep_order(values):
    seen = set()
    result = []
    for value in values:
        key = value.strip().upper()
        if not key or key in seen:
            continue
        seen.add(key)
        result.append(value.strip())
    return result


def sort_text_lines_by_visual_position(df):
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
        by=sort_cols, ascending=True, na_position="last", kind="mergesort"
    )
    df = df.drop(columns=["_sort_date"])
    return df


def sort_processed_crew_dataframe(df):
    if df.empty or "PDF_DATE" not in df.columns:
        return df

    df = df.copy()
    df["_sort_date"] = pd.to_datetime(df["PDF_DATE"], errors="coerce")

    for col in ["PAGE", "START_TOP", "START_LINE", "PDF_ORDER"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    sort_cols = ["_sort_date"]
    for col in ["SOURCE_FILE", "PAGE", "START_TOP", "START_LINE", "PDF_ORDER"]:
        if col in df.columns:
            sort_cols.append(col)

    df = df.sort_values(
        by=sort_cols, ascending=True, na_position="last", kind="mergesort"
    )
    df = df.drop(columns=["_sort_date"])
    return df


def build_processed_crew_sheet_from_text(df_text):
    if df_text.empty:
        return pd.DataFrame()

    for col in [
        "PDF_DATE",
        "YEAR_MONTH",
        "source_file",
        "source_folder",
        "page",
        "line_no",
        "visual_top",
        "text",
    ]:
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

        if doc_key != last_doc_key:
            current_group = None
            last_doc_key = doc_key
            if doc_key not in group_seq_by_doc:
                group_seq_by_doc[doc_key] = 0

        if is_noise_line(line):
            continue

        flight_no = detect_new_flight_from_line(line)

        if flight_no:
            group_seq_by_doc[doc_key] += 1
            group_seq = group_seq_by_doc[doc_key]

            current_group = {
                "PDF_DATE": pdf_date,
                "YEAR_MONTH": year_month,
                "PDF_ORDER": group_seq,
                "PAGE": row.get("page", ""),
                "START_LINE": row.get("line_no", ""),
                "START_TOP": row.get("visual_top", ""),
                "FLIGHT_NO": flight_no,
                "ALL_LINES": [line],
                "RAW_FLIGHT_LINE": line,
                "SOURCE_FILE": source_file,
                "SOURCE_FOLDER": source_folder,
            }
            groups.append(current_group)
            continue

        if current_group:
            current_group["ALL_LINES"].append(line)

    result_rows = []
    for group in groups:
        full_group_text = " ".join(group.get("ALL_LINES", [])).upper()

        # 1. SELF 및 당일출국 문구가 전체 그룹 내에 존재하면 완전히 제외 (UA805, AA281 등)
        if "SELF" in full_group_text or re.search(r"당일\s*출국", full_group_text):
            continue

        # 2. 그룹 내부 라인별로 Route(호텔)와 Crew 매핑 처리 (호텔이 다르면 별도 행으로 분리)
        route_entries = []
        current_entry = None

        for line in group["ALL_LINES"]:
            line_route = extract_route_raw_from_line(line)
            line_names = extract_crew_names_from_line(line)

            if line_route:
                # 새로운 호텔/경로를 만나면 별도 entry로 추가
                if current_entry is None or current_entry["route"] != line_route:
                    current_entry = {"route": line_route, "names": []}
                    route_entries.append(current_entry)

                if line_names:
                    current_entry["names"].extend(line_names)
            else:
                if line_names:
                    if current_entry is not None:
                        current_entry["names"].extend(line_names)
                    else:
                        current_entry = {"route": "", "names": line_names}
                        route_entries.append(current_entry)

        # 경로 라인이 따로 감지되지 않은 경우 기본 처리
        if not route_entries:
            all_names = []
            for line in group["ALL_LINES"]:
                all_names.extend(extract_crew_names_from_line(line))
            all_route = ""
            for line in group["ALL_LINES"]:
                r = extract_route_raw_from_line(line)
                if r:
                    all_route = r
                    break
            if all_names:
                route_entries.append({"route": all_route, "names": all_names})
        else:
            # 첫 entry에 route가 없으나 이후 라인에 route가 있을 경우 기본 대표 경로 보정
            default_route = ""
            for e in route_entries:
                if e["route"]:
                    default_route = e["route"]
                    break
            for e in route_entries:
                if not e["route"]:
                    e["route"] = default_route

        # 최종 행(Row) 생성
        for entry in route_entries:
            unique_names = deduplicate_keep_order(entry["names"])
            if not unique_names:
                continue

            result_rows.append({
                "PDF_DATE": group["PDF_DATE"],
                "FLIGHT_NO": group["FLIGHT_NO"],
                "CREW_NAMES": " / ".join(unique_names),
                "ROUTE_RAW": entry["route"],
                " ": "",
                "  ": "",
                "   ": "",
                "    ": "",
                "CREW_COUNT": len(unique_names),
                "YEAR_MONTH": group["YEAR_MONTH"],
                "PDF_ORDER": group["PDF_ORDER"],
                "PAGE": group["PAGE"],
                "START_LINE": group["START_LINE"],
                "START_TOP": group.get("START_TOP", ""),
                "RAW_FLIGHT_LINE": group["RAW_FLIGHT_LINE"],
                "SOURCE_FILE": group["SOURCE_FILE"],
                "SOURCE_FOLDER": group["SOURCE_FOLDER"],
            })

    result_df = pd.DataFrame(result_rows)
    if result_df.empty:
        return result_df

    preferred_columns = [
        "PDF_DATE",
        "FLIGHT_NO",
        "CREW_NAMES",
        "ROUTE_RAW",
        " ",
        "  ",
        "   ",
        "    ",
        "CREW_COUNT",
        "YEAR_MONTH",
        "PDF_ORDER",
        "PAGE",
        "START_LINE",
        "START_TOP",
        "RAW_FLIGHT_LINE",
        "SOURCE_FILE",
        "SOURCE_FOLDER",
    ]

    existing_columns = [col for col in preferred_columns if col in result_df.columns]
    remaining_columns = [col for col in result_df.columns if col not in existing_columns]

    result_df = result_df[existing_columns + remaining_columns]
    result_df = sort_processed_crew_dataframe(result_df)

    return result_df


def style_excel_file(excel_path):
    wb = load_workbook(excel_path)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    date_fill = PatternFill("solid", fgColor="FFF2CC")
    date_font = Font(color="9C6500", bold=True)

    thin_gray = Side(style="thin", color="D9E2F3")
    border = Border(
        left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray
    )

    for ws in wb.worksheets:
        if ws.max_row < 1:
            continue

        ws.freeze_panes = "A2"

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        pdf_date_col = None
        year_month_col = None

        for col_idx in range(1, ws.max_column + 1):
            header_value = ws.cell(row=1, column=col_idx).value
            if header_value == "PDF_DATE":
                pdf_date_col = col_idx
            if header_value == "YEAR_MONTH":
                year_month_col = col_idx

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center")

        if pdf_date_col:
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=pdf_date_col)
                cell.fill = date_fill
                cell.font = date_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

        if year_month_col:
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=year_month_col)
                cell.alignment = Alignment(horizontal="center", vertical="center")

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
                            bottom=thin_gray,
                        )
                previous_date = current_date

        ws.auto_filter.ref = ws.dimensions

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

        ws.row_dimensions[1].height = 22

    wb.save(excel_path)


def write_monthly_excel_files(df_tables, df_text, df_log):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if df_log.empty:
        print("저장할 데이터가 없습니다.")
        return

    df_processed_crew = build_processed_crew_sheet_from_text(df_text)
    month_values = sorted(df_log["YEAR_MONTH"].dropna().unique())

    for year_month in month_values:
        if year_month == "UNKNOWN_MONTH":
            output_file = OUTPUT_DIR / "pdf_data_UNKNOWN_MONTH.xlsx"
        else:
            output_file = OUTPUT_DIR / f"pdf_data_{year_month}.xlsx"

        month_tables = (
            df_tables[df_tables["YEAR_MONTH"] == year_month].copy()
            if not df_tables.empty
            else pd.DataFrame()
        )
        month_text = (
            df_text[df_text["YEAR_MONTH"] == year_month].copy()
            if not df_text.empty
            else pd.DataFrame()
        )
        month_log = (
            df_log[df_log["YEAR_MONTH"] == year_month].copy()
            if not df_log.empty
            else pd.DataFrame()
        )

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
            month_processed_crew.to_excel(
                writer, sheet_name="PROCESSED_CREW", index=False
            )
            month_tables.to_excel(
                writer, sheet_name="TABLE_DATA_SORTED", index=False
            )
            month_text.to_excel(
                writer, sheet_name="TEXT_LINES_SORTED", index=False
            )
            month_log.to_excel(writer, sheet_name="LOG", index=False)

        style_excel_file(output_file)
        print(f"월별 엑셀 생성 완료: {output_file}")


def extract_date_from_filename(pdf_path):
    filename = pdf_path.name
    match = re.search(r"(\d{4}-\d{2}-\d{2})", filename)
    if match:
        return match.group(1)
    return None


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if not PDF_BASE_DIR.exists():
        print(f"[오류] 입력 폴더 경로를 찾을 수 없습니다: {PDF_BASE_DIR}")
        return

    all_pdf_files = sorted(PDF_BASE_DIR.rglob("*.pdf"))

    if not all_pdf_files:
        print(f"[알림] {PDF_BASE_DIR} 경로에 PDF 파일이 하나도 없습니다.")
        return

    user_input = input(
        "추출할 월을 입력하세요 (예: 08 또는 8, 2026-08 / 엔터 시 전체): "
    ).strip()

    pdf_files = []

    if user_input:
        digits = re.sub(r"\D", "", user_input)
        month_num = int(digits[-2:]) if len(digits) >= 1 else None

        if month_num and 1 <= month_num <= 12:
            month_str = f"{month_num:02d}"
            month_abbr = [k for k, v in MONTH_MAP.items() if v == month_str]
            abbr_str = month_abbr[0] if month_abbr else ""

            print(f"-> 검색 키워드: 월 번호 '{month_str}', 약어 '{abbr_str}'")

            for p in all_pdf_files:
                target_text = f"{p.parent.name} / {p.name}".upper()
                if month_str in target_text or (abbr_str and abbr_str in target_text):
                    pdf_files.append(p)
        else:
            pdf_files = [p for p in all_pdf_files if user_input.upper() in str(p).upper()]
    else:
        pdf_files = all_pdf_files

    print(f"\n[검색 결과] 총 {len(pdf_files)}개의 PDF 파일이 선택되었습니다.")

    if not pdf_files:
        print(f"입력하신 '{user_input}' 조건에 일치하는 PDF 파일/폴더를 찾지 못했습니다.")
        print("현재 존재하는 하위 폴더 목록:")
        subfolders = set(p.parent.name for p in all_pdf_files)
        for folder in sorted(subfolders):
            print(f" - {folder}")
        return

    print("파싱 작업을 시작합니다...\n")

    table_rows = []
    text_rows = []
    log_rows = []

    for pdf_path in pdf_files:
        print(f"-> 파싱 중: {pdf_path.parent.name} / {pdf_path.name}")

        pdf_date, date_raw_text = extract_pdf_date(pdf_path)
        if not pdf_date:
            pdf_date = extract_date_from_filename(pdf_path)

        year_month = get_year_month(pdf_date)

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
            "text_lines": len(extracted_texts),
        })

    df_tables = pd.DataFrame(table_rows)
    df_text = pd.DataFrame(text_rows)
    df_log = pd.DataFrame(log_rows)

    write_monthly_excel_files(df_tables, df_text, df_log)
    print("\n[완료] 특정 월 데이터 추출 및 엑셀 생성 성공!")


if __name__ == "__main__":
    main()