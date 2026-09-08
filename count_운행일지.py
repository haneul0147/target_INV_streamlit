import pandas as pd

# 1. 관제 엑셀 파일 불러오기
df = pd.read_excel("운행일지.xlsx")

# 2. 날짜 컬럼을 datetime 타입으로 변환 및 '일자(Day)' 추출
df['운행일자'] = pd.to_datetime(df['운행일자'])
df['일자'] = df['운행일자'].dt.day

# 3. 특정 위치(거점) 방문 데이터만 필터링
target_location = "인천공항 T1"
filtered_df = df[df['방문거점'] == target_location]

# 4. 차량별로 방문한 날짜를 정렬·중복 제거 후 '1, 3, 5' 형태로 결합
result = (
    filtered_df.groupby('차량번호')['일자']
    .apply(lambda days: ", ".join(map(str, sorted(days.unique()))))
    .reset_index()
)

# 5. 컬럼명 변경 및 결과 확인
result.columns = ['차량번호', '방문일자']
print(result)