import os
import glob
import pdfplumber
import pandas as pd

# 1. PDF 파일들이 모여있는 폴더 경로 지정 (상대 경로)
pdf_folder = "data"
# 만약 절대 경로로 지정하고 싶다면 아래처럼 작성하세요.
# pdf_folder = r"C:\Users\사용자이름\Documents\MyProject\data"

# 2. 폴더 내의 모든 .pdf 파일 경로를 리스트로 가져오기
pdf_files = glob.glob(os.path.join(pdf_folder, "*.pdf"))

# 모든 파일에서 추출한 데이터를 담을 마스터 리스트
all_combined_data = []
header = None

# 3. 반복문을 통해 각 PDF 파일을 하나씩 열기
for file_path in pdf_files:
    print(f"현재 읽고 있는 파일: {os.path.basename(file_path)}")
    
    with pdfplumber.open(file_path) as pdf:
        for page in pdf.pages:
            table = page.extract_table()
            if table:
                # 첫 번째 파일의 첫 번째 페이지에서 엑셀의 '헤더(컬럼명)'를 추출
                if header is None:
                    header = table[0]  # 첫 번째 행을 컬럼명으로 사용
                    all_combined_data.extend(table[1:]) # 데이터 부분만 추가
                else:
                    # 그 다음 파일이나 페이지부터는 헤더를 제외하고 데이터만 누적
                    all_combined_data.extend(table[1:])

# 4. 판다스 데이터프레임으로 변환 후 엑셀 저장
if all_combined_data and header:
    df = pd.DataFrame(all_combined_data, columns=header)
    
    # 최종 결과물 엑셀 저장 (매번 덮어쓰기 되므로 날짜를 붙여 관리하면 좋습니다)
    output_filename = "통합_데일리_데이터.xlsx"
    df.to_excel(output_filename, index=False)
    print(f"✨ 모든 PDF 데이터 통합 완료! 저장된 파일: {output_filename}")
else:
    print("❌ 폴더 내에 PDF 파일이 없거나 표 데이터를 찾지 못했습니다.")