import os
import re
import numpy as np
import pandas as pd

# 1. 엑셀 파일 로드 (기존 설정)
file_path = "UPS&FX_2026년_자료정리.xlsx"
df = pd.read_excel(file_path, sheet_name="UPS")

# [추천] 컬럼 이름에 'Unnamed'가 들어간 열을 모두 필터링하여 제거
df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

# 날짜 전처리 (월별 카운트를 위해 필요)
df["DATE"] = pd.to_datetime(df["DATE"])
df["MONTH"] = df["DATE"].dt.to_period("M")

flight_col = "FLIGHT"
df[flight_col] = df[flight_col].astype(str).str.strip().str.upper()

# .cumcount()는 그룹별로 0, 1, 2, 3... 처럼 데이터가 몇 번째로 등장하는지 번호를 매깁니다.
df["dup_index"] = df.groupby(["DATE", flight_col]).cumcount()

ups_filtered = df[df['dup_index']<2] 

# 4. 필터링된 데이터로 월별 최종 건수 계산
final_summary = ups_filtered.groupby("MONTH").size().to_frame(name="UPS_COUNT")


# 5. 결과 확인
# -------------------------------------------------------------
print("=== UPS 월별 최종 건수 결과 (동일날짜/편명 최대 2건 제한) ===")
print(final_summary)