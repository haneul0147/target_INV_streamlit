from datetime import datetime
from pathlib import Path
import re
import tkinter as tk
from tkinter import filedialog

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import pdfplumber

MONTH_MAP = {
    "JAN": "01", "FEB": "02", "MAR": "03", "APR": "04",
    "MAY": "05", "JUN": "06", "JUL": "07", "AUG": "08",
    "SEP": "09", "OCT": "10", "NOV": "11", "DEC": "12",
}

def get_year_from_path(pdf_path):
    text = str(pdf_path)
    match = re.search(r"(20\d{2})", text)
    if match: return match.group(1)
    return str(datetime.now().year)

def parse_date_text(date_text, pdf_path):
    if not date_text: return None
    text = date_text.upper()
    year_from_path = get_year_from_path(pdf_path)
    match = re.search(r"(20\d{2})[-./](\d{1,2})[-./](\d{1,2})", text)
    if match: return f"{match.group(1)}-{int(match.group(2)):02d}-{int(match.group(3)):02d}"
    match = re.search(r"\b(\d{1,2})\s*([A-Z]{3})\s*(20\d{2})\b", text)
    if match:
        month_text = match.group(2)
        if month_text in MONTH_MAP: return f"{match.group(3)}-{MONTH_MAP[month_text]}-{int(match.group(1)):02d}"
    match = re.search(r"\b(\d{1,2})\s*([A-Z]{3})\b", text)
    if match:
        month_text = match.group(2)
        if month_text in MONTH_MAP: return f"{year_from_path}-{MONTH_MAP[month_text]}-{int(match.group(1)):02d}"
    return None

def extract_pdf_date(pdf_path):
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages: return None, ""
            page = pdf.pages[0]
            width, height = page.width, page.height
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
    if not pdf_date: return "UNKNOWN_MONTH"
    try:
        dt = pd.to_datetime(pdf_date)
        return dt.strftime("%Y-%m")
    except Exception:
        return "UNKNOWN_MONTH"

def normalize_table(table):
    cleaned_rows = []
    for row in table:
        if not row: continue
        cleaned_row = ["" if cell is None else str(cell).strip() for cell in row]
        if any(cleaned_row): cleaned_rows.append(cleaned_row)
    if not cleaned_rows: return []
    max_cols = max(len(row) for row in cleaned_rows)
    return [row + [""] * (max_cols - len(row)) for row in cleaned_rows]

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
                            "PDF_DATE": pdf_date, "YEAR_MONTH": year_month,
                            "source_folder": pdf_path.parent.name, "source_file": pdf_path.name,
                            "page": page_no, "table_no": table_no, "row_no": row_index,
                        }
                        for col_index, value in enumerate(row, start=1):
                            row_data[f"col_{col_index}"] = value
                        all_rows.append(row_data)
    except Exception as e:
        all_rows.append({
            "PDF_DATE": pdf_date, "YEAR_MONTH": year_month, "source_folder": pdf_path.parent.name,
            "source_file": pdf_path.name, "page": "", "table_no": "", "row_no": "", "error": str(e),
        })
    return all_rows

def extract_visual_lines_from_page(page, y_tolerance=3):
    words = page.extract_words(x_tolerance=2, y_tolerance=3, use_text_flow=False, keep_blank_chars=False)
    if not words: return []
    words = sorted(words, key=lambda w: (round(float(w["top"]), 1), float(w["x0"])))
    lines, current_words, current_top = [], [], None
    for word in words:
        word_top = float(word["top"])
        if current_top is None:
            current_top, current_words = word_top, [word]
            continue
        if abs(word_top - current_top) <= y_tolerance: current_words.append(word)
        else:
            current_words = sorted(current_words, key=lambda w: float(w["x0"]))
            line_text = " ".join(w["text"] for w in current_words).strip()
            if line_text: lines.append({"visual_top": current_top, "text": line_text})
            current_top, current_words = word_top, [word]
    if current_words:
        current_words = sorted(current_words, key=lambda w: float(w["x0"]))
        line_text = " ".join(w["text"] for w in current_words).strip()
        if line_text: lines.append({"visual_top": current_top, "text": line_text})
    return lines

def extract_text_lines_from_pdf(pdf_path, pdf_date, year_month):
    text_rows = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page_no, page in enumerate(pdf.pages, start=1):
                visual_lines = extract_visual_lines_from_page(page)
                for line_no, item in enumerate(visual_lines, start=1):
                    line = item["text"].strip()
                    if line:
                        text_rows.append({
                            "PDF_DATE": pdf_date, "YEAR_MONTH": year_month, "source_folder": pdf_path.parent.name,
                            "source_file": pdf_path.name, "page": page_no, "line_no": line_no,
                            "visual_top": item["visual_top"], "text": line,
                        })
    except Exception as e:
        text_rows.append({"PDF_DATE": pdf_date, "YEAR_MONTH": year_month, "source_folder": pdf_path.parent.name, "source_file": pdf_path.name, "page": "", "line_no": "", "visual_top": "", "text": "", "error": str(e)})
    return text_rows

def sort_dataframe_by_pdf_date(df):
    if df.empty or "PDF_DATE" not in df.columns: return df
    df["_sort_date"] = pd.to_datetime(df["PDF_DATE"], errors="coerce")
    sort_cols = ["_sort_date"] + [c for c in ["source_file", "page", "row_no", "line_no"] if c in df.columns]
    df = df.sort_values(by=sort_cols, ascending=True, na_position="last").drop(columns=["_sort_date"])
    return df

def clean_text(value):
    return "" if pd.isna(value) else str(value).replace("\n", " ").strip()

def extract_crew_names_from_line(line):
    text = clean_text(line).upper()
    role_name_pattern = re.compile(r"\b(?:RCAPT|CAPT|CPT|RF/O|RFO|F/O|FO|FR/P|FRP|S/O|SO|CKAIR|CK\s*AIR|DHD)\s*:?\s*([A-Z]\.\s*[A-Z][A-Z'’\-]+)", re.IGNORECASE)
    names = []
    for match in role_name_pattern.finditer(text):
        name = re.sub(r"\s+", " ", match.group(1)).strip()
        name = re.sub(r"\s+(?:MR|MRS|MS)$", "", name)
        if name: names.append(name.upper())
    return names

def detect_new_flight_from_line(line):
    text = clean_text(line).upper()
    compact = re.sub(r"[^A-Z0-9]", "", text)
    if "PAX" in compact:
        match = re.search(r"\b([A-Z]{2,3}\d{2,5}[A-Z]?)\b", text)
        if match and not match.group(1).startswith("PAX"): return match.group(1)
    match = re.match(r"^\s*FX\s+(\d{3,5})-\d{1,3}\b", text)
    if match: return f"FX{match.group(1)}"
    match = re.match(r"^\s*(\d{3,5})-\d{1,3}\b", text)
    if match: return f"FX{match.group(1)}"
    return None

def extract_route_raw_from_line(line):
    text = re.sub(r"\s+", " ", clean_text(line).upper())
    place_pattern = r"(?:GRAND\s+HYATT|ICN\s+HYATT|SHERATON|T1|T2|SPOT|RAMP|여객)"
    match = re.search(rf"({place_pattern})\s*-\s*({place_pattern})", text, re.IGNORECASE)
    if match:
        return f"{re.sub(r' ', ' ', match.group(1).strip())}-{re.sub(r' ', ' ', match.group(2).strip())}"
    return ""

def is_noise_line(line):
    text = clean_text(line).upper()
    noise_starts = ["P :", "S :", "T :", "NOTE", "DAILY WORK PLAN", "CIQ ACTIVITY", "REMARKS", "FLT NBR", "CREW LIST", "ALERT", "PICK-UP", "RESER", "RESERVATION", "G/T", "D3 DATE", "DATE :"]
    return any(text.startswith(k) for k in noise_starts)

def deduplicate_keep_order(values):
    seen, result = set(), []
    for v in values:
        k = v.strip().upper()
        if k and k not in seen:
            seen.add(k)
            result.append(v.strip())
    return result

def sort_text_lines_by_visual_position(df):
    if df.empty: return df
    df = df.copy()
    df["_sort_date"] = pd.to_datetime(df["PDF_DATE"], errors="coerce")
    for col in ["visual_top", "page", "line_no"]:
        if col in df.columns: df[col] = pd.to_numeric(df[col], errors="coerce")
    sort_cols = ["_sort_date", "source_file", "page", "visual_top", "line_no"]
    return df.sort_values(by=sort_cols, ascending=True, na_position="last", kind="mergesort").drop(columns=["_sort_date"])

def sort_processed_crew_dataframe(df):
    if df.empty or "PDF_DATE" not in df.columns: return df
    df = df.copy()
    df["_sort_date"] = pd.to_datetime(df["PDF_DATE"], errors="coerce")
    for col in ["PAGE", "START_TOP", "START_LINE", "PDF_ORDER"]:
        if col in df.columns: df[col] = pd.to_numeric(df[col], errors="coerce")
    sort_cols = ["_sort_date"] + [c for c in ["SOURCE_FILE", "PAGE", "START_TOP", "START_LINE", "PDF_ORDER"] if c in df.columns]
    return df.sort_values(by=sort_cols, ascending=True, na_position="last", kind="mergesort").drop(columns=["_sort_date"])

def extract_flight_time(lines):
    time_pickup, time_eta_etd = "", ""
    for line in lines:
        text = str(line).upper()
        # "L"을 제외하고 숫자 포맷(00:00)만 추출하도록 수정
        match_eta = re.search(r'(ETA|ETD)\s*(\d{2}:\d{2})', text)
        if match_eta: time_eta_etd = match_eta.group(2).strip()
        
        all_times = re.findall(r'\d{2}:\d{2}', text)
        if all_times:
            if match_eta:
                eta_time_str = match_eta.group(2).strip()
                other_times = [t for t in all_times if t.strip() != eta_time_str]
                if other_times: time_pickup = other_times[-1].strip()
            else:
                time_pickup = all_times[-1].strip()
                
    return time_pickup if time_pickup else time_eta_etd

def build_processed_crew_sheet_from_text(df_text):
    if df_text.empty: return pd.DataFrame()
    for col in ["PDF_DATE", "YEAR_MONTH", "source_file", "source_folder", "page", "line_no", "visual_top", "text"]:
        if col not in df_text.columns: df_text[col] = ""
    df = sort_text_lines_by_visual_position(df_text.copy())
    flight_blocks, current_block, last_doc_key, group_seq_by_doc = [], None, None, {}

    for _, row in df.iterrows():
        pdf_date, source_file, line = row.get("PDF_DATE", ""), row.get("source_file", ""), clean_text(row.get("text", ""))
        if not line: continue
        doc_key = (str(pdf_date), str(source_file))
        if doc_key != last_doc_key: current_block, last_doc_key = None, doc_key
        if doc_key not in group_seq_by_doc: group_seq_by_doc[doc_key] = 0
        if is_noise_line(line): continue

        flight_no = detect_new_flight_from_line(line)
        names = extract_crew_names_from_line(line)
        route = extract_route_raw_from_line(line)

        if flight_no:
            group_seq_by_doc[doc_key] += 1
            current_block = {
                "PDF_DATE": pdf_date, "YEAR_MONTH": row.get("YEAR_MONTH", ""), "PDF_ORDER": group_seq_by_doc[doc_key],
                "PAGE": row.get("page", ""), "START_LINE": row.get("line_no", ""), "START_TOP": row.get("visual_top", ""),
                "FLIGHT_NO": flight_no, "SOURCE_FILE": source_file, "SOURCE_FOLDER": row.get("source_folder", ""),
                "lines_info": []
            }
            flight_blocks.append(current_block)
        if current_block:
            current_block["lines_info"].append({"text": line, "crews": names, "route": route})

    result_rows = []
    for block in flight_blocks:
        lines_info = block["lines_info"]
        for i, info in enumerate(lines_info):
            text_upper = info["text"].replace(" ", "").upper()
            if "당일출국" in text_upper or "SELF" in text_upper:
                if info["crews"]: info["crews"] = []
                else:
                    for j in range(i - 1, -1, -1):
                        if lines_info[j]["crews"]: lines_info[j]["crews"] = []; break

        sub_groups = []
        for info in lines_info:
            c, r = info["crews"], info["route"]
            if not sub_groups:
                sub_groups.append({"route": r, "crews": list(c), "raw_lines": [info["text"]]})
                continue
            if r:
                if not sub_groups[-1]["route"] or sub_groups[-1]["route"] == r:
                    sub_groups[-1]["route"] = r; sub_groups[-1]["crews"].extend(c); sub_groups[-1]["raw_lines"].append(info["text"])
                else: sub_groups.append({"route": r, "crews": list(c), "raw_lines": [info["text"]]})
            else: sub_groups[-1]["crews"].extend(c); sub_groups[-1]["raw_lines"].append(info["text"])

        for sub in sub_groups:
            unique_names = deduplicate_keep_order(sub["crews"])
            if not unique_names: continue
            ex_time = extract_flight_time(sub["raw_lines"]) or extract_flight_time([info["text"] for info in lines_info])
            result_rows.append({
                "PDF_DATE": block["PDF_DATE"], "FLIGHT_NO": block["FLIGHT_NO"], "CREW_NAMES": " / ".join(unique_names),
                "ROUTE_RAW": sub["route"], "CREW_COUNT": len(unique_names), "TIME": ex_time,
                "YEAR_MONTH": block["YEAR_MONTH"], "PDF_ORDER": block["PDF_ORDER"], "PAGE": block["PAGE"],
                "START_LINE": block["START_LINE"], "START_TOP": block.get("START_TOP", ""),
                "RAW_FLIGHT_LINE": " \n ".join(sub["raw_lines"]), "SOURCE_FILE": block["SOURCE_FILE"], "SOURCE_FOLDER": block["SOURCE_FOLDER"],
            })

    result_df = pd.DataFrame(result_rows)
    if result_df.empty: return result_df
    pref_cols = ["PDF_DATE", "FLIGHT_NO", "CREW_NAMES", "ROUTE_RAW", "CREW_COUNT", "TIME", "YEAR_MONTH", "PDF_ORDER", "PAGE", "START_LINE", "START_TOP", "RAW_FLIGHT_LINE", "SOURCE_FILE", "SOURCE_FOLDER"]
    result_df = result_df[[c for c in pref_cols if c in result_df.columns] + [c for c in result_df.columns if c not in pref_cols]]
    return sort_processed_crew_dataframe(result_df)

def create_time_schedule_sheet(df):
    if df.empty or "TIME" not in df.columns: return pd.DataFrame()
    res_df = df.copy()
    
    # 시간 정렬을 위해 00:00 포맷을 기준으로 변환
    res_df["_sort_time"] = pd.to_datetime(res_df["TIME"], format="%H:%M", errors="coerce")
    res_df = res_df.sort_values(by=["PDF_DATE", "_sort_time", "FLIGHT_NO"], na_position="last")
    
    # F열(TIME)까지만 남기고, PDF_DATE 대신 사용할 타겟 컬럼 지정
    target_cols = ["FLIGHT_NO", "CREW_NAMES", "ROUTE_RAW", "CREW_COUNT", "TIME"]
    
    final_rows, prev_hour, prev_date = [], None, None
    idx = 1
    
    for _, row in res_df.iterrows():
        curr_time, curr_date = str(row.get("TIME", "")).strip(), row.get("PDF_DATE", "")
        
        # HH:MM 형태에서 앞자리 '시(Hour)'만 추출
        curr_hour = ""
        if curr_time:
            match = re.search(r"(\d{1,2}):\d{2}", curr_time)
            if match:
                curr_hour = match.group(1)
        
        # '시간(Hour)'이 달라지거나 '날짜'가 바뀔 때만 빈 행을 삽입
        if prev_hour is not None and curr_time != "":
            if curr_hour != prev_hour or curr_date != prev_date:
                blank_row = {"INDEX": ""}
                for col in target_cols:
                    blank_row[col] = ""
                final_rows.append(blank_row)
                
        # 데이터 행 추가 (PDF_DATE 대신 INDEX 삽입)
        data_row = {"INDEX": idx}
        for col in target_cols:
            data_row[col] = row.get(col, "")
            
        final_rows.append(data_row)
        idx += 1
        
        # 이전 비교값을 현재 행의 '시(Hour)'와 '날짜'로 업데이트
        prev_hour, prev_date = curr_hour, curr_date
        
    return pd.DataFrame(final_rows)

def style_excel_file(excel_path):
    wb = load_workbook(excel_path)
    # 파스텔 톤 배경색
    header_fill, header_font = PatternFill("solid", fgColor="E2E9F3"), Font(color="333333", bold=True)
    idx_fill, idx_font = PatternFill("solid", fgColor="F2F4F8"), Font(color="333333", bold=True)
    
    # 기본 얇은 선
    thin_border = Side(style="thin", color="000000")
    border = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
    # 빈칸 전용 투명 선
    no_border = Border()
    no_fill = PatternFill(fill_type=None)
    
    for ws in wb.worksheets:
        if ws.max_row < 1: continue
        ws.freeze_panes = "A2"
        
        # 띄어쓰기로 생성한 "빈 열"의 인덱스 찾기
        gap_cols = []
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=1, column=col_idx).value
            if val in [" ", "  "]:
                gap_cols.append(col_idx)
                
        # 1. 헤더 스타일 적용 (빈 열은 투명하게 처리)
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=col_idx)
            if col_idx in gap_cols:
                cell.value = None  # 헤더 텍스트 제거
                cell.border = no_border
                cell.fill = no_fill
            else:
                cell.fill, cell.font, cell.alignment, cell.border = header_fill, header_font, Alignment(horizontal="center", vertical="center"), border
                
        pdf_date_col, index_col = None, None
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=1, column=col_idx).value
            if val == "PDF_DATE": pdf_date_col = col_idx
            if val == "INDEX": index_col = col_idx
            
        # 2. 데이터 행 스타일 적용 (빈 열은 테두리 생략)
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                if cell.column in gap_cols:
                    cell.border = no_border
                    cell.fill = no_fill
                else:
                    cell.border = border
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                
        # INDEX 또는 PDF_DATE 열에 연한 배경색 적용
        target_col = index_col if index_col else pdf_date_col
        if target_col:
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=target_col)
                if str(cell.value).strip() and cell.column not in gap_cols:
                    cell.fill, cell.font = idx_fill, idx_font
                    
        # 3. 필터(AutoFilter) 적용 범위 설정
        if gap_cols:
            # 빈 열이 나타나기 직전 열(예: F열)까지만 필터를 설정하여, 빈 열에 필터 화살표가 생기지 않도록 차단
            last_filter_col = get_column_letter(gap_cols[0] - 1)
            ws.auto_filter.ref = f"A1:{last_filter_col}{ws.max_row}"
        else:
            ws.auto_filter.ref = ws.dimensions
        
        # 4. 컬럼 너비 조정 (빈 열은 좁게, 나머지는 글자 크기에 맞춰 자동 확장)
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            
            if col_idx in gap_cols:
                ws.column_dimensions[col_letter].width = 4  # 시각적 분리 공간 넓이 설정
                continue
                
            max_length = 0
            for row_idx in range(1, min(ws.max_row, 300) + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val:
                    val_str = str(val)
                    lines = val_str.split('\n')
                    longest_line = max(lines, key=len)
                    max_length = max(max_length, len(longest_line) * 1.3)
                    
            ws.column_dimensions[col_letter].width = min(max(max_length + 2, 10), 100)
            
        ws.row_dimensions[1].height = 22
        
    wb.save(excel_path)

def write_single_excel_file(df_tables, df_text, df_log, output_path):
    if df_log.empty:
        print("저장할 데이터가 없습니다.")
        return
        
    df_processed_crew = build_processed_crew_sheet_from_text(df_text)
    
    # 시간대별 시트 생성 (PDF_DATE가 필요하므로 변경 전에 실행)
    df_time_schedule = create_time_schedule_sheet(df_processed_crew)
    
    # PDF_순서_SKD 시트를 위해 PDF_DATE 삭제 및 INDEX 번호 추가
    if not df_processed_crew.empty and "PDF_DATE" in df_processed_crew.columns:
        df_processed_crew.insert(0, "INDEX", range(1, len(df_processed_crew) + 1))
        df_processed_crew = df_processed_crew.drop(columns=["PDF_DATE"])
        
    # ★ 추가: TIME 컬럼 바로 뒤에 빈 열 2개 삽입
    if not df_processed_crew.empty and "TIME" in df_processed_crew.columns:
        time_idx = df_processed_crew.columns.get_loc("TIME")
        # 컬럼 이름이 중복되지 않게 띄어쓰기 1개, 2개로 설정하여 추가
        df_processed_crew.insert(time_idx + 1, " ", "")
        df_processed_crew.insert(time_idx + 2, "  ", "")
        
    df_tables = sort_dataframe_by_pdf_date(df_tables)
    df_text = sort_dataframe_by_pdf_date(df_text)
    df_log = sort_dataframe_by_pdf_date(df_log)
    
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        if not df_time_schedule.empty: 
            df_time_schedule.to_excel(writer, sheet_name="시간대별", index=False)
        else: 
            pd.DataFrame([{"Message": "No data"}]).to_excel(writer, sheet_name="시간대별", index=False)
        
        if not df_processed_crew.empty: 
            df_processed_crew.to_excel(writer, sheet_name="PDF_순서_SKD", index=False)
        else: 
            pd.DataFrame([{"Message": "No data"}]).to_excel(writer, sheet_name="PDF_순서_SKD", index=False)
        
        if not df_tables.empty: 
            df_tables.to_excel(writer, sheet_name="TABLE_DATA_SORTED", index=False)
        else: 
            pd.DataFrame([{"Message": "No data"}]).to_excel(writer, sheet_name="TABLE_DATA_SORTED", index=False)
        
        if not df_text.empty: 
            df_text.to_excel(writer, sheet_name="TEXT_LINES_SORTED", index=False)
        else: 
            pd.DataFrame([{"Message": "No data"}]).to_excel(writer, sheet_name="TEXT_LINES_SORTED", index=False)
        
        df_log.to_excel(writer, sheet_name="LOG", index=False)
        
    style_excel_file(output_path)
    print(f"\n[완료] 엑셀 파일이 성공적으로 저장되었습니다: {output_path}")
    
def extract_date_from_filename(pdf_path):
    match = re.search(r"(\d{4}-\d{2}-\d{2})", pdf_path.name)
    return match.group(1) if match else None

def main():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    print("변환할 PDF 파일을 선택해주세요...")
    pdf_file_path = filedialog.askopenfilename(title="분석할 PDF 파일 선택", filetypes=[("PDF 파일", "*.pdf"), ("모든 파일", "*.*")])
    if not pdf_file_path:
        print("파일 선택이 취소되었습니다.")
        return
    pdf_path = Path(pdf_file_path)
    output_excel_path = filedialog.asksaveasfilename(title="엑셀 저장 위치 선택", initialfile=f"{pdf_path.stem}_변환결과.xlsx", defaultextension=".xlsx", filetypes=[("Excel 파일", "*.xlsx")])
    if not output_excel_path:
        print("저장이 취소되었습니다.")
        return
    print(f"\n-> 파싱 시작: {pdf_path.name}")
    pdf_date, date_raw_text = extract_pdf_date(pdf_path)
    if not pdf_date: pdf_date = extract_date_from_filename(pdf_path)
    year_month = get_year_month(pdf_date)
    extracted_tables = extract_tables_from_pdf(pdf_path, pdf_date, year_month)
    extracted_texts = extract_text_lines_from_pdf(pdf_path, pdf_date, year_month)
    df_tables = pd.DataFrame(extracted_tables)
    df_text = pd.DataFrame(extracted_texts)
    df_log = pd.DataFrame([{"PDF_DATE": pdf_date, "YEAR_MONTH": year_month, "source_folder": pdf_path.parent.name, "source_file": pdf_path.name, "date_raw_text_top_right": date_raw_text, "table_rows": len(extracted_tables), "text_lines": len(extracted_texts)}])
    
    write_single_excel_file(df_tables, df_text, df_log, output_excel_path)

if __name__ == "__main__":
    main()