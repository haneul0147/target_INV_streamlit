import pdfplumber
import pandas as pd
import numpy as np
import os
import re

# -------------------------
# 1️⃣ PDF 경로와 Excel 경로
# -------------------------
pdf_path = r"D:\Users\Airman02\Desktop\조하늘\python\CIQ Daily Activity 06FEB.pdf"
output_path = r"D:\Users\Airman02\Desktop\조하늘\python\output.xlsx"

# -------------------------
# 2️⃣ 미리 지정할 컬럼 이름
# -------------------------
columns = ["Tail_NBR", "Flight", "Crew", "Col4", "Alert", "Pick-up", "vehicle", "G/T","ETD","SKD_TIME", "page"]


# 3️⃣ Pick-up 처리: 영문+숫자, '/' 포함 값 삭제
# -------------------------
def clear_pickup(value):
    if pd.isna(value):
        return value
    value = str(value).strip()
    # 영문+숫자 패턴 삭제
    if re.search(r'[A-Za-z]+\d+', value):
        return ""
    # '/' 포함 값 삭제
    if "/" in value:
        return ""
    return value

# -------------------------
# 3️⃣ PDF 열고 표 추출
# -------------------------
all_tables = []

with pdfplumber.open(pdf_path) as pdf:
    for page_num, page in enumerate(pdf.pages, start=1):
        tables = page.extract_tables()
        for table in tables:
            df = pd.DataFrame(table)
            
            # 컬럼 수 맞추기
            if len(df.columns) < len(columns) - 1:  # page 컬럼 제외
                for _ in range(len(columns) - 1 - len(df.columns)):
                    df[len(df.columns)] = ""
            elif len(df.columns) > len(columns) - 1:
                df = df.iloc[:, :len(columns) - 1]

            # 페이지 컬럼 추가
            df["page"] = page_num
            # 컬럼 이름 지정
            df.columns = columns

                # Flight 컬럼 처리: '-' 또는 '/' 뒤 제거
            # -------------------------
            df["Flight"] = df["Flight"].astype(str).str.split(r'[-/]', n=1, expand=True)[0]
            
             # G/T 컬럼 처리: 값이 "G/T"인 행 삭제
            # -------------------------
            df = df[df["G/T"].astype(str) != "G/T"]
            
               # Crew 컬럼 처리: ':' 이전 문자열 삭제
            # -------------------------
            df["Crew"] = df["Crew"].astype(str).str.split(":", n=1).str[-1]
            
               # Pick-up 컬럼 처리
            # -------------------------
            df["Pick-up"] = df["Pick-up"].apply(clear_pickup)
            
            # 1️⃣ 빈 문자열과 공백을 None으로 통일
            # 1️⃣ 문자열 "None"또한  None으로 통일
            df = df.replace(r'^\s*$', None, regex=True)  # 공백, 빈 문자열
            df = df.replace("None", None)                # 문자열 "None"

            # 2️⃣ 확인할 컬럼 리스트
            cols_to_check = ["Flight", "Crew", "Col4", "Alert", "Pick-up", "vehicle", "G/T", "ETD"]
            
            # 3️⃣ 모든 값이 None인 행 삭제
            df = df.dropna(subset=cols_to_check, how="all")


            # SKD_TIME 생성 (inbound -> ETA 기준 / outbound -> pick-up 시간 기준)
            def assign_skd(row):
                etd_value = str(row["ETD"])
                
                if "ETA" in etd_value:
                    return etd_value.replace("ETA ", "")
                elif "ETD" in etd_value:
                    return row["Pick-up"]
                else:
                    return None  # 둘 다 없으면 NaN
             
            df["SKD_TIME"] = df.apply(assign_skd, axis=1)
            
             
            print(df["Crew"])
            # CREW 컬럼의 데이터 확인 
            
            # 26.02.10 문제 확인하기     
            # Crew 합치기 (같은 편이지만 셀의 위치로 크루 이름만 덩그라니 있는 경우 해결)
            # if "Crew" in df.columns:
            #     for i in range(1, len(df)):
            #         #Flight, G/T, vehicle 컬럼 존재 여부 확인
            #         cols_check = [c for c in ["Flight", "G/T", "vehicle"] if c in df.columns]
            #         if pd.notna(df.loc[i, "Crew"]) and df.loc[i, cols_check].isna().all():
            #             df.loc[i-1, "Crew"] = f"{df.loc[i-1, 'Crew']},{df.loc[i, 'Crew']}"
            #             df.drop(i, inplace=True)
            #     df = df.reset_index(drop=True)
            
            
            all_tables.append(df)
            
            

# -------------------------
# 4️⃣ Excel 저장
# -------------------------
os.makedirs(os.path.dirname(output_path), exist_ok=True)

with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    for i, df in enumerate(all_tables, start=1):
        df_to_save = df.drop(columns=["Tail_NBR","page","Alert"])  # Tail_NBR 제외
        df_to_save.to_excel(writer, sheet_name=f"table_{i}", index=False)

# -------------------------
# 5️⃣ 완료 메시지
# -------------------------
if os.path.exists(output_path):
    print(f"✅ PDF가 '{output_path}'로 성공적으로 변환되었습니다!")
else:
    print("❌ 저장 실패, 경로를 확인해주세요.")