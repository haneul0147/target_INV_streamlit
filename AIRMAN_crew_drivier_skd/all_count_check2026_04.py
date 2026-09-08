import pandas as pd
import os
import re
import warnings
import calendar
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')


# =========================================================
# 1. 기본 설정
# 승무원 운송 상세 내역 정리하는 파일로 몇개 하였는지 카운터 하는 코드
TARGET_MONTH = "8월"      # 7월 파일이면 "7월"로 변경
DEFAULT_YEAR = 2026       # 월별 날짜 수 계산용

base_path = os.path.dirname(os.path.abspath(__file__))


def clean_text(value):
    """공백, 특수 공백 정리"""
    if pd.isna(value):
        return ""
    return str(value).replace("\xa0", " ").strip()


def clean_name(value):
    """담당자명 정리"""
    return clean_text(value).replace(" ", "")


def find_excel_file(folder_path, target_month):
    """
    현재 폴더에서 '6월 운송팀 휴무일.xlsx' 같은 파일 자동 찾기
    일반 공백 / 특수 공백 모두 대응
    """
    folder = Path(folder_path)

    candidates = []

    for file in folder.glob("*.xlsx"):
        if file.name.startswith("~$"):
            continue

        normalized_name = clean_text(file.name)

        if (
            target_month in normalized_name
            and "운송팀" in normalized_name
            and "휴무일" in normalized_name
        ):
            candidates.append(file)

    if not candidates:
        return None

    return candidates[0]


input_file = find_excel_file(base_path, TARGET_MONTH)

if input_file is None:
    print("❌ [파일 없음] 파일을 찾을 수 없습니다.")
    print(f"현재 위치: {base_path}")
    print(f"찾는 월: {TARGET_MONTH}")
    print("--- 현재 폴더에 있는 파일 목록 ---")
    print(os.listdir(base_path))
    raise SystemExit


file_path = str(input_file)

# 파일명에서 6월, 7월 같은 월 정보 추출
match = re.search(r'(\d{1,2}월)', clean_text(input_file.name))

if match:
    month_text = match.group(1)
else:
    month_text = TARGET_MONTH

month_number = int(month_text.replace("월", ""))

# 예: 6월 수송 데이터
data_sheet_name = f"{month_text} 수송 데이터"


# =========================================================
# 2. 함수 정의
# =========================================================
def classify_flight(code):
    """
    편명 기준으로 CARGO / CC 분류

    CARGO 조건:
    - 5X로 시작
    - FX로 시작
    - 숫자로만 구성된 편명
    """
    if pd.isna(code):
        return pd.NA

    text = clean_text(code).upper()

    # 6127.0 형태로 읽힌 경우 6127로 변환
    text = re.sub(r"\.0$", "", text)

    if text == "":
        return pd.NA

    is_fx_5x = text.startswith(("5X", "FX"))
    is_pure_number = text.isdigit()

    if is_fx_5x or is_pure_number:
        return "CARGO"
    else:
        return "CC"


def normalize_day(value):
    """
    날짜 값을 최종적으로 1~31 숫자로 변환

    처리 가능 예:
    - 1
    - 20
    - "21"
    - "21.0"
    - "2026-06-21"
    - "2026-06-21 00:00:00"
    - 엑셀 날짜 형식
    """
    if pd.isna(value):
        return pd.NA

    # pandas Timestamp / datetime 처리
    if isinstance(value, pd.Timestamp):
        return int(value.day)

    text = clean_text(value)

    if text == "" or text.lower() in ["nan", "none"]:
        return pd.NA

    # 1) 20, 21, 22 같은 숫자 날짜 먼저 처리
    parsed_number = pd.to_numeric(text, errors="coerce")

    if pd.notna(parsed_number):
        day_num = int(parsed_number)

        if 1 <= day_num <= 31:
            return day_num

    # 2) 2026-06-21 같은 날짜 형식 처리
    parsed_date = pd.to_datetime(text, errors="coerce")

    if pd.notna(parsed_date):
        return int(parsed_date.day)

    return pd.NA


# =========================================================
# 3. 메인 실행
# =========================================================
try:
    print(f"✅ 파일을 찾았습니다: {file_path}")

    excel_file = pd.ExcelFile(file_path)

    # 시트명 확인
    if data_sheet_name not in excel_file.sheet_names:
        possible_sheets = [
            sheet for sheet in excel_file.sheet_names
            if month_text in sheet and "수송" in sheet
        ]

        if possible_sheets:
            data_sheet_name = possible_sheets[0]
        else:
            raise Exception(
                f"'{data_sheet_name}' 시트를 찾을 수 없습니다. "
                f"현재 시트 목록: {excel_file.sheet_names}"
            )

    print(f"✅ 사용할 시트명: {data_sheet_name}")

    # header=None으로 읽어서 직접 헤더 행 찾기
    df_raw = pd.read_excel(file_path, sheet_name=data_sheet_name, header=None)

    # =====================================================
    # 4. 헤더 행 찾기
    # =====================================================
    header_row_idx = None

    for idx, row in df_raw.iterrows():
        row_values = [clean_text(v) for v in row.tolist()]

        if "날짜" in row_values and "편명" in row_values and "담당자" in row_values:
            header_row_idx = idx
            break

    if header_row_idx is None:
        raise Exception("'날짜', '편명', '담당자'가 있는 헤더 행을 찾지 못했습니다.")

    # 헤더 적용
    columns = [clean_text(v) for v in df_raw.iloc[header_row_idx].tolist()]
    df_data = df_raw.iloc[header_row_idx + 1:].copy()
    df_data.columns = columns

    # 빈 컬럼 제거
    valid_columns = [
        col for col in df_data.columns
        if col not in ["", "nan", "None"]
    ]

    df_data = df_data.loc[:, valid_columns]

    # 중복 컬럼 제거
    df_data = df_data.loc[:, ~df_data.columns.duplicated()]

    # 필수 컬럼 확인
    required_columns = ["날짜", "편명", "담당자"]

    missing_columns = [
        col for col in required_columns
        if col not in df_data.columns
    ]

    if missing_columns:
        raise Exception(f"필수 컬럼이 없습니다: {missing_columns}")

    # 필요한 컬럼만 사용
    df_data = df_data[["날짜", "편명", "담당자"]].copy()

    # 완전 빈 행 제거
    df_data = df_data.dropna(how="all").copy()

    # 날짜가 병합셀인 경우 아래 행들이 비어 있을 수 있으므로 날짜 채우기
    df_data["날짜"] = df_data["날짜"].replace("", pd.NA).ffill()

    # 편명 정리
    df_data["편명"] = df_data["편명"].apply(clean_text)

    # 편명이 없는 행 제거
    df_data = df_data[df_data["편명"] != ""].copy()

    # =====================================================
    # 5. 구분 자동 생성
    # =====================================================
    df_data["구분"] = df_data["편명"].apply(classify_flight)

    df_data = df_data[df_data["구분"].isin(["CARGO", "CC"])].copy()

    df_data["구분"] = pd.Categorical(
        df_data["구분"],
        categories=["CARGO", "CC"],
        ordered=True
    )

    # =====================================================
    # 6. 담당자 순서 고정
    # =====================================================
    my_worker_order = [
        "전민호", "노용민", "김영옥", "김진호", "최정열",
        "이동섭", "김훈태", "황성만", "장기덕", "이종엽", "권기대",
        "김금진", "김성진","이영진"
    ]

    df_data["담당자"] = df_data["담당자"].apply(clean_name)

    unknown_workers = df_data.loc[
        ~df_data["담당자"].isin(my_worker_order),
        "담당자"
    ].unique()

    if len(unknown_workers) > 0:
        print("⚠️ 담당자 목록에 없는 값이 있습니다.")
        print("아래 값들은 결과에서 제외됩니다:")
        print(unknown_workers)

    # 고정 담당자 목록에 있는 사람만 사용
    df_data = df_data[df_data["담당자"].isin(my_worker_order)].copy()

    df_data["담당자"] = pd.Categorical(
        df_data["담당자"],
        categories=my_worker_order,
        ordered=True
    )

    # =====================================================
    # 7. 날짜 컬럼 정리
    # =====================================================
    df_data["날짜_원본"] = df_data["날짜"]

    df_data["날짜"] = df_data["날짜"].apply(normalize_day)

    bad_date_rows = df_data[df_data["날짜"].isna()]

    if not bad_date_rows.empty:
        print("⚠️ 날짜로 변환하지 못한 행이 있습니다.")
        print(bad_date_rows[["날짜_원본", "편명", "담당자"]].head(20))

    df_data = df_data.dropna(subset=["날짜"]).copy()
    df_data["날짜"] = df_data["날짜"].astype(int)

    # =====================================================
    # 8. 확인용 출력 - 황성만 20일 이후
    # =====================================================
    print("===== 황성만 20일 이후 데이터 확인 =====")

    check_hwang = (
        df_data[
            (df_data["담당자"] == "황성만") &
            (df_data["날짜"] >= 20)
        ]
        .groupby(["날짜", "구분"])
        .size()
        .unstack(fill_value=0)
        .reindex(range(20, 31), fill_value=0)
    )

    print(check_hwang)

    # =====================================================
    # 9. 피벗 테이블 생성
    # =====================================================
    cargo_cc_order = ["CARGO", "CC"]

    desired_columns = pd.MultiIndex.from_product(
        [my_worker_order, cargo_cc_order],
        names=["담당자", "구분"]
    )

    # 해당 월의 마지막 날짜 계산
    last_day = calendar.monthrange(DEFAULT_YEAR, month_number)[1]
    date_index = range(1, last_day + 1)

    if df_data.empty:
        pivot_result = pd.DataFrame(
            0,
            index=date_index,
            columns=desired_columns
        )
    else:
        pivot_result = df_data.pivot_table(
            index="날짜",
            columns=["담당자", "구분"],
            values="편명",
            aggfunc="count",
            fill_value=0,
            observed=False,
            sort=False
        )

        # 날짜 1일부터 말일까지 모두 표시
        pivot_result = pivot_result.reindex(index=date_index, fill_value=0)

        # 담당자별 CARGO / CC 순서 고정
        pivot_result = pivot_result.reindex(columns=desired_columns, fill_value=0)

    pivot_result = pivot_result.fillna(0).astype(int)

    # =====================================================
    # 10. 엑셀 저장 - 담당자별 CARGO / CC 병합 헤더
    # =====================================================
    output_file = input_file.parent / f"{month_text}_담당자_업무현황.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = f"{month_text}_업무현황"

    # 스타일
    center = Alignment(horizontal="center", vertical="center")
    bold_font = Font(bold=True)
    white_bold_font = Font(bold=True, color="FFFFFF")

    header_fill = PatternFill("solid", fgColor="1F4E78")
    sub_header_fill = PatternFill("solid", fgColor="D9EAF7")

    thin_side = Side(style="thin", color="BFBFBF")
    blue_side = Side(style="medium", color="0070C0")

    normal_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side
    )

    top_blue_border = Border(
        left=thin_side,
        right=thin_side,
        top=blue_side,
        bottom=thin_side
    )

    # A1:A2 날짜 병합
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    ws.cell(row=1, column=1, value="날짜")

    # 담당자 헤더 생성
    col = 2

    for worker in my_worker_order:
        # 담당자 이름 2칸 병합
        ws.merge_cells(
            start_row=1,
            start_column=col,
            end_row=1,
            end_column=col + 1
        )

        ws.cell(row=1, column=col, value=worker)

        # 하위 구분
        ws.cell(row=2, column=col, value="CARGO")
        ws.cell(row=2, column=col + 1, value="CC")

        col += 2

    # 데이터 입력
    start_row = 3

    for r_idx, date_value in enumerate(pivot_result.index, start=start_row):
        ws.cell(row=r_idx, column=1, value=int(date_value))

        col = 2

        for worker in my_worker_order:
            for gubun in cargo_cc_order:
                value = pivot_result.loc[date_value, (worker, gubun)]
                ws.cell(row=r_idx, column=col, value=int(value))
                col += 1

    max_row = ws.max_row
    max_col = ws.max_column

    # 전체 스타일 적용
    for row in ws.iter_rows(
        min_row=1,
        max_row=max_row,
        min_col=1,
        max_col=max_col
    ):
        for cell in row:
            cell.alignment = center
            cell.border = normal_border

    # 담당자 헤더 스타일
    for cell in ws[1]:
        cell.font = white_bold_font
        cell.fill = header_fill
        cell.border = top_blue_border

    # CARGO / CC 헤더 스타일
    for cell in ws[2]:
        cell.font = bold_font
        cell.fill = sub_header_fill
        cell.border = normal_border

    # 날짜 헤더 스타일
    ws["A1"].font = white_bold_font
    ws["A1"].fill = header_fill
    ws["A1"].border = top_blue_border

    # 열 너비
    ws.column_dimensions["A"].width = 8

    for col_num in range(2, max_col + 1):
        col_letter = get_column_letter(col_num)
        ws.column_dimensions[col_letter].width = 9

    # 행 높이
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 22

    # 틀 고정
    ws.freeze_panes = "B3"

    # 저장
    wb.save(output_file)

    print(f"✅ 저장 완료: {output_file}")


except Exception as e:
    print(f"❌ 오류 발생: {e}")