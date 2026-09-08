import pandas as pd
import os
import warnings

warnings.filterwarnings('ignore',category=UserWarning,module='openxl')

# 1. 파일 이름 (확장자까지 정확히)
file_name = '8월\xa0운송팀\xa0휴무일.xlsx'

# 2. 현재 이 파이썬 파일이 있는 위치를 자동으로 파악
base_path = os.path.dirname(os.path.abspath(__file__))
file_path = os.path.join(base_path, file_name)

if not os.path.exists(file_path):
    print("❌ [파일 없음] 파일을 찾을 수 없습니다.")
    print(f"현재 위치: {base_path}")
    print(f"찾고 있는 이름: {file_name}")
    print("--- 현재 폴더에 있는 파일 목록 ---")
    print(os.listdir(base_path))
else:
    try:  
        # 3. 데이터 로드
        print(f"✅ 파일을 찾았습니다: {file_path}")
        df_data = pd.read_excel(file_path, sheet_name='8월 수송 데이터')
        df_holiday = pd.read_excel(file_path, sheet_name='휴무일')
        
        df_data = df_data.drop(df_data.columns[0],axis=1)
        # 1. 0번 행에 있는 값(번호, 날짜, 편명 등)을 가져와서 컬럼명으로 지정
        df_data.columns = df_data.iloc[0]
        # 2. 제목으로 써먹은 0번 행은 이제 데이터에서는 삭제
        df_data = df_data.drop(df_data.index[0])
        
        # 3. '항공사' 열까지만 남기고 그 뒤의 쓸모없는 열들은 제거
        # '항공사'라는 글자가 있는 위치를 찾아서 그 앞까지만 슬라이싱합니다.
        if '항공사' in df_data.columns:
            df_data = df_data.loc[:, :'항공사']
            
            # 마지막 데이터 5개 보기 1곳이라도 데이터 있으면 표기 됨 
            # print(df_data.tail())

        # 1. 컬럼 갯수 확인 
        worker_count = len(df_holiday.columns)
        
        # 필요한 날짜/편명/담당자만 나눈 데이터 df_data_compare
        df_data_compare = df_data[["날짜","편명","담당자"]]
        # print(df_data[["날짜","편명","담당자"]])
        df_groupby_list = df_data_compare.groupby("담당자")["날짜"].nunique()
        print("각 근무자의 총 근무 수")
        print(df_groupby_list)
        
        print("휴무지원 각 담당자별 일 수")
        result_driver = {}
        
        
        # 2. 0부터 컬럼 갯수만큼 반복하기 
        for i in range(worker_count):
            #담당자 이름 가져오기 
            name = df_holiday.columns[i]
            matched_dates = []
            
            # i번째 컬럼의 이름 가져오기
            for date in df_holiday.iloc[:,i]:
                
                if pd.isna(date):
                    continue
                
                date = int(date)
                # print(date)
                
                # 타입이 달라서 설정하기 
                # type(date) -> int
                # type(name) -> str
                # type(df_data_compare["날짜"] - > serise
            
                # 값이 같으면 match_condition 변수에 넣어둠
                # 타입에 문제 (series는 true/false 만 답하기 때문에 문제가 됨)
                match_condition = (df_data_compare["담당자"] == name) & (df_data_compare["날짜"] == date)
                
                # 마지막으로 휴무지원 이름과 날짜 적기 
                if match_condition.any():
                   print(name +" "+ str(date)+"일")
                   

                # print(match_condition)
                    

        # 휴무일 리스트화
        # holidays = set(df_holiday.values.flatten())

        # # 4. 휴무 지원 판별 (날짜가 휴무일에 있고 실적이 0보다 큰 경우)
        # # 열 이름('날짜', '수송실적')이 실제 엑셀과 같은지 꼭 확인하세요!
        # support_df = df_data[df_data['날짜'].isin(holidays) & (df_data['수송실적'] > 0)].copy()
        # support_df['비고'] = '휴무지원'

        # # 5. 결과 저장
        # output_path = os.path.join(base_path, '휴무지원_결과.xlsx')
        # support_df.to_excel(output_path, index=False)
        
        # print(f"🎉 성공! {len(support_df)}건의 데이터를 찾았습니다.")
        # print(f"저장 위치: {output_path}")

    except Exception as e:
        print(f"❌ 오류 발생: {e}")