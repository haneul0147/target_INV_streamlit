import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

# ==========================================
# 1. 엑셀 파일 로드 및 날짜 데이터 분리
# ==========================================
file_path = "UPS&FX_2026년_자료정리.xlsx"
df = pd.read_excel(file_path, sheet_name="FEDEX")

# Unnamed 컬럼 제거
df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

# DATE 컬럼을 기반으로 연도(year)와 월(month)을 분리하여 새로운 열 생성
df['DATE'] = pd.to_datetime(df['DATE'])
df['year'] = df['DATE'].dt.year
df['month'] = df['DATE'].dt.month

# ==========================================
# 2. 연도별/월별 순수 운행 건수 집계
# ==========================================
monthly_df = df.groupby(['year', 'month']).size().reset_index(name='total_trips')

# 연도별로 데이터 분리
df_2025 = monthly_df[monthly_df['year'] == 2025].sort_values('month').copy()
df_2026_act = monthly_df[(monthly_df['year'] == 2026) & (monthly_df['month'] <= 4)].sort_values('month').copy()

# ==========================================
# 3. 25년과 26년의 차이(성장 배수) 계산
# ==========================================
# 1월부터 4월까지 각 월별 [26년 실적 / 25년 실적]의 평균을 구합니다.
diff_rates = []
for m in range(1, 5):
    val_25 = df_2025.loc[df_2025['month'] == m, 'total_trips'].values[0]
    val_26 = df_2026_act.loc[df_2026_act['month'] == m, 'total_trips'].values[0]
    diff_rates.append(val_26 / val_25)

avg_diff_rate = np.mean(diff_rates) # 25년 대비 26년의 평균 차이 배수
print(f"▶ [분석 결과] 올해 1~4월은 작년 동기 대비 평균 {avg_diff_rate:.2f}배 수준으로 운행 중입니다.")

# ==========================================
# 4. 차이를 반영한 26년 4월 이후(5~12월) 예상치 계산
# ==========================================
pred_records = []
# 선을 매끄럽게 잇기 위해 '26년 4월 실제 실적'을 예상선의 시작점으로 추가
v26_04 = df_2026_act.loc[df_2026_act['month'] == 4, 'total_trips'].values[0]
pred_records.append({'month': 4, 'total_trips': v26_04})

# 5월부터 12월까지 [작년 동월 실적 * 차이 배수]로 예상치 산출
for m in range(5, 13):
    val_25 = df_2025.loc[df_2025['month'] == m, 'total_trips'].values[0]
    pred_val = int(round(val_25 * avg_diff_rate)) # 소수점 반올림하여 정수화
    pred_records.append({'month': m, 'total_trips': pred_val})

df_2026_pred = pd.DataFrame(pred_records).sort_values('month')

# ==========================================
# 5. 시각화 (실적선 2개 + 예상선 1개)
# ==========================================
plt.figure(figsize=(13, 6))
plt.rcParams['font.family'] = 'Malgun Gothic' # 한글 깨짐 방지
plt.rcParams['axes.unicode_minus'] = False

# ① 2025년 전체 실적 추이선 (초록색 실선)
plt.plot(df_2025['month'], df_2025['total_trips'], marker='o', color='#3daf50', linewidth=2, label='2025년 실적')

# ② 2026년 1~4월 실제 실적선 (진한 청색 실선)
plt.plot(df_2026_act['month'], df_2026_act['total_trips'], marker='o', color='#2c3e50', linewidth=3, label='2026년 실적 (1~4월)')

# ③ 2026년 4~12월 예상 추이선 (오렌지색 대시 점선)
plt.plot(df_2026_pred['month'], df_2026_pred['total_trips'], marker='X', color='#e67e22', linestyle='--', linewidth=2.5, label='2026년 예상 추이 (5~12월)')

# 그래프 레이아웃 설정
plt.title('2025 vs 2026 운행 추이 비교 및 4월 이후 예상선 (FEDEX)', fontsize=15, pad=15, fontweight='bold')
plt.xlabel('월 (Month)', fontsize=11)
plt.ylabel('총 운행 건수 (건)', fontsize=11)
plt.xticks(range(1, 13), [f'{i}월' for i in range(1, 13)])
plt.grid(True, linestyle=':', alpha=0.6)
plt.legend(loc='upper left', fontsize=10)

# --- 그래프 위에 숫자(건수) 표시 ---
# 2025년 실적 글자 표시 (라인 아래쪽에 표시하여 겹침 방지)
for _, row in df_2025.iterrows():
    plt.text(row['month'], row['total_trips'] - 12, f"{row['total_trips']}건", color='#7f8c8d', ha='center', fontsize=8)

# 2026년 실제 실적 글자 표시
for _, row in df_2026_act.iterrows():
    plt.text(row['month'], row['total_trips'] + 8, f"{row['total_trips']}건", color='#2c3e50', ha='center', fontweight='bold', fontsize=9)

# 2026년 예상 추이 글자 표시 (5월부터만 표시)
for _, row in df_2026_pred[df_2026_pred['month'] > 4].iterrows():
    plt.text(row['month'], row['total_trips'] + 8, f"{row['total_trips']}건", color='#e67e22', ha='center', fontweight='bold', fontsize=9)

plt.tight_layout()
plt.show()