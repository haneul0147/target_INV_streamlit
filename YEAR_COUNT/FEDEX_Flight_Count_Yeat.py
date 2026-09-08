import os
import re
import numpy as np
import pandas as pd

# 1. 엑셀 파일 로드 (기존 설정)
file_path = "UPS&FX_2026년_자료정리.xlsx"
df = pd.read_excel(file_path, sheet_name="FEDEX")

# [추천] 컬럼 이름에 'Unnamed'가 들어간 열을 모두 필터링하여 제거
df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

# 날짜 전처리 (월별 카운트를 위해 필요)
df["DATE"] = pd.to_datetime(df["DATE"])
df["MONTH"] = df["DATE"].dt.to_period("M")

flight_col = "FLIGHT"
df[flight_col] = df[flight_col].astype(str).str.strip().str.upper()

# CARGO 조건에 맞는 행만 필터링해서 월별 개수 세기
cond_cargo = df[flight_col].str.contains("FX") | df[flight_col].str.match(r"^\d+$")
cargo_counts = df[cond_cargo].groupby("MONTH").size()
# COMM 조건에 맞는 행만 필터링해서 월별 개수 세기
cond_comm = ~cond_cargo & df[flight_col].str.contains(r"[A-Z]")
comm_counts = df[cond_comm].groupby("MONTH").size()


# 3. 두 결과를 하나의 깔끔한 표로 합치기
final_summary = pd.DataFrame({
    "CARGO": cargo_counts,
    "COMM": comm_counts
}).fillna(0).astype(int)

print("=== 월별 최종 건수 결과 ===")
print(final_summary)
