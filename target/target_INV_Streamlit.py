import streamlit as st
import pandas as pd
import time

st.set_page_config(page_title="입금 정산 매칭", layout="centered")

st.title("입금 정산 매칭")

# ---------------- 목표 금액 ----------------

target = st.number_input("입금 총액", step=1000, format="%d")

st.markdown("---")

# ---------------- 금액 입력 ----------------

st.markdown("### 개별 입금 금액 입력")
st.caption("여러 줄 입력 또는 엑셀 복사 후 붙여넣기 가능")

raw_input = st.text_area(
    "금액 목록",
    height=250,
    placeholder="예시:\n10000\n25000\n30000\n..."
)

# ---------------- 입력 파싱 ----------------

values = []

if raw_input:
    lines = raw_input.replace(",", "").splitlines()

    for line in lines:
        line = line.strip()
        if line:
            try:
                values.append(int(line))
            except:
                pass

# ---------------- 입력 요약 ----------------

input_total = sum(values)

st.markdown(f"""
입력 건수: {len(values)}건  
입력 합계: {input_total:,.0f} 원
""")

st.markdown("---")

# ---------------- 조합 알고리즘 ----------------

def subset_sum(nums, target):
    result = []
    nums.sort()

    def backtrack(start, current, total):
        if total == target:
            result.append(current.copy())
            return
        if total > target:
            return

        for i in range(start, len(nums)):
            current.append(nums[i])
            backtrack(i + 1, current, total + nums[i])
            current.pop()

    backtrack(0, [], 0)
    result.sort(key=lambda x: len(x))
    return result

# ---------------- 실행 ----------------

if st.button("조합 분석 실행", use_container_width=True):

    if len(values) == 0:
        st.error("금액을 입력하십시오.")
        st.stop()

    start_time = time.time()
    results = subset_sum(values, target)
    elapsed = round(time.time() - start_time, 3)

    st.write(f"검색 결과: {len(results)}건 | 처리시간: {elapsed}초")
    st.markdown("---")

    if results:
        report_data = []

        for idx, comb in enumerate(results, 1):
            report_data.append([f"[조합 {idx}]"])
            for num in comb:
                report_data.append([f"{num:,.0f} 원"])
            report_data.append([f"합계: {sum(comb):,.0f} 원"])
            report_data.append([""])

        result_df = pd.DataFrame(report_data, columns=["정산 결과"])

        st.dataframe(result_df, use_container_width=True)

        st.download_button(
            "CSV 다운로드",
            result_df.to_csv(index=False),
            "settlement_result.csv",
            "text/csv",
            use_container_width=True
        )

    else:
        st.warning("일치하는 조합이 없습니다.")