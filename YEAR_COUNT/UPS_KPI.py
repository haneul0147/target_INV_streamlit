import pandas as pd
import numpy as np
import matplotlib.pyplot as plt

# ==========================================
# [사용자 설정] 2025년 월별 순수 운행 건수 직접 기입
# ==========================================
# 1월부터 12월까지의 실제 실적 건수를 숫자로 적어주세요.
data_2025 = {
    1: 305,  # 1월 건수
    2: 251,  # 2월 건수
    3: 307,  # 3월 건수
    4: 279,  # 4월 건수
    5: 292,  # 5월 건수
    6: 301,  # 6월 건수
    7: 311,  # 7월 건수
    8: 303,  # 8월 건수
    9: 279,  # 9월 건수
    10: 283, # 10월 건수
    11: 298, # 11월 건수
    12: 311  # 12월 건수
}

# 딕셔너리를 데이터프레임으로 변환
df_2025 = pd.DataFrame(list(data_2025.items()), columns=['month', 'total_trips']).sort_values('month')

# ==========================================
# 1. 엑셀 파일 로드 및 날짜 데이터 분리 (2026년용)
# ==========================================
file_path = "UPS&FX_2026년_자료정리.xlsx"
df = pd.read_excel(file_path, sheet_name="UPS")

# Unnamed 컬럼 제거
df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

# DATE 컬럼을 기반으로 연도(year)와 월(month)을 분리하여 새로운 열 생성
df['DATE'] = pd.to_datetime(df['DATE'])
df['year'] = df['DATE'].dt.year
df['month'] = df['DATE'].dt.month

# ==========================================
# 2. 2026년 월별 실제 운행 건수 집계 (1~4월)
# ==========================================
# 엑셀 전체 데이터에서 연도/월별로 건수를 세어줍니다.
monthly_df = df.groupby(['year', 'month']).size().reset_index(name='total_trips')

# 2026년 1~4월 실제 실적만 추출
df_2026_act = monthly_df[(monthly_df['year'] == 2026) & (monthly_df['month'] <= 4)].sort_values('month').copy()

# ==========================================
# 3. 25년과 26년의 차이(성장 배수) 계산
# ==========================================
# 직접 기입한 25년 실적과 엑셀에서 집계된 26년 실적을 비교합니다.
diff_rates = []
for m in range(1, 5):
    val_25_series = df_2025.loc[df_2025['month'] == m, 'total_trips'].values
    val_26_series = df_2026_act.loc[df_2026_act['month'] == m, 'total_trips'].values
    
    if len(val_25_series) > 0 and len(val_26_series) > 0:
        val_25 = val_25_series[0]
        val_26 = val_26_series[0]
        if val_25 > 0:  # 0으로 나누기 방지
            diff_rates.append(val_26 / val_25)

# 1~4월 비교를 통한 평균 성장 배수 산출
if diff_rates:
    avg_diff_rate = np.mean(diff_rates)
else:
    avg_diff_rate = 1.0

print(f"▶ [분석 결과] 올해 1~4월은 작년 동기 대비 평균 {avg_diff_rate:.2f}배 수준으로 운행 중입니다.")

# ==========================================
# 4. 차이를 반영한 26년 4월 이후(5~12월) 예상치 계산
# ==========================================
pred_records = []

# 선을 자연스럽게 잇기 위해 '26년 4월 실제 실적'을 예상선의 시작점으로 추가
v26_04_series = df_2026_act.loc[df_2026_act['month'] == 4, 'total_trips'].values
if len(v26_04_series) > 0:
    v26_04 = v26_04_series[0]
    pred_records.append({'month': 4, 'total_trips': v26_04})

# 5월부터 12월까지 [직접 입력한 25년 동월 실적 * 성장 배수]로 예상치 산출
for m in range(5, 13):
    val_25_series = df_2025.loc[df_2025['month'] == m, 'total_trips'].values
    if len(val_25_series) > 0:
        val_25 = val_25_series[0]
        pred_val = int(round(val_25 * avg_diff_rate))  # 정수형으로 반올림
        pred_records.append({'month': m, 'total_trips': pred_val})

df_2026_pred = pd.DataFrame(pred_records).sort_values('month')

# ==========================================
# 5. 시각화 (실적선 2개 + 예상선 1개)
# ==========================================
plt.figure(figsize=(13, 6))
plt.rcParams['font.family'] = 'Malgun Gothic'  # 한글 깨짐 방지
plt.rcParams['axes.unicode_minus'] = False

# ① 2025년 전체 실적 추이선 (초록색 실선 - 수동 입력 기반)
plt.plot(df_2025['month'], df_2025['total_trips'], marker='o', color="#3daf50", linewidth=2, label='2025년 실적 (수동입력)')

# ② 2026년 1~4월 실제 실적선 (진한 청색 실선 - 엑셀 데이터 기반)
if not df_2026_act.empty:
    plt.plot(df_2026_act['month'], df_2026_act['total_trips'], marker='o', color='#2c3e50', linewidth=3, label='2026년 실적 (1~4월)')

# ③ 2026년 4~12월 예상 추이선 (오렌지색 대시 점선 - 예측 계산 기반)
if not df_2026_pred.empty:
    plt.plot(df_2026_pred['month'], df_2026_pred['total_trips'], marker='X', color='#e67e22', linestyle='--', linewidth=2.5, label='2026년 예상 추이 (5~12월)')

# 그래프 레이아웃 설정
plt.title('2025 vs 2026 운행 추이 비교 및 4월 이후 예상선 (UPS)', fontsize=15, pad=30, fontweight='bold')
plt.xlabel('월 (Month)', fontsize=11, labelpad=10)
plt.ylabel('총 운행 건수 (건)', fontsize=11, labelpad=10)
plt.xticks(range(1, 13), [f'{i}월' for i in range(1, 13)])
plt.grid(True, linestyle=':', alpha=0.6)

# --- 그래프 위에 숫자(건수) 표시 ---
for _, row in df_2025.iterrows():
    plt.text(row['month'], row['total_trips'] - 12, f"{row['total_trips']}건", color='#7f8c8d', ha='center', fontsize=8)

for _, row in df_2026_act.iterrows():
    plt.text(row['month'], row['total_trips'] + 8, f"{row['total_trips']}건", color='#2c3e50', ha='center', fontweight='bold', fontsize=9)

if not df_2026_pred.empty:
    for _, row in df_2026_pred[df_2026_pred['month'] > 4].iterrows():
        plt.text(row['month'], row['total_trips'] + 8, f"{row['total_trips']}건", color='#e67e22', ha='center', fontweight='bold', fontsize=9)

plt.tight_layout()
plt.show()