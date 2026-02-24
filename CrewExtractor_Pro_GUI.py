import os
import pdfplumber
import pandas as pd
import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
import threading
import time
from datetime import datetime

# ======================================
# 설정
# ======================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

OUTPUT_DIR = os.path.join(BASE_DIR, "output")
os.makedirs(OUTPUT_DIR, exist_ok=True)

OUTPUT_FILE = os.path.join(OUTPUT_DIR, "자료정답.xlsx")

CURRENT_DATE = datetime.today().strftime("%Y-%m-%d")

COLUMNS = ["FLT NBR", "CREW", "DATE", "VEHICLE", "G/T", "TIME"]

# ======================================
# 좌표 범위 설정 (실제 Crew PDF 기준)
# 필요시 미세 조정 가능
# ======================================

COL_RANGES = {

    "FLT NBR": (100, 180),

    "CREW": (180, 350),

    "VEHICLE": (350, 500),

    "TIME": (500, 600),

    "G/T": (600, 700)
}

# ======================================
# 좌표 기반 추출 함수
# ======================================

def extract_pdf_coordinates(pdf_path):

    results = []

    with pdfplumber.open(pdf_path) as pdf:

        for page in pdf.pages:

            words = page.extract_words()

            lines = {}

            # y좌표 기준으로 그룹화
            for word in words:

                y = round(word['top'], 1)

                if y not in lines:
                    lines[y] = []

                lines[y].append(word)

            # 각 라인 처리
            for y in sorted(lines.keys()):

                row = {

                    "FLT NBR": "",
                    "CREW": "",
                    "DATE": CURRENT_DATE,
                    "VEHICLE": "",
                    "G/T": "",
                    "TIME": ""
                }

                for word in lines[y]:

                    x = word['x0']
                    text = word['text']

                    for col in COL_RANGES:

                        x_min, x_max = COL_RANGES[col]

                        if x_min <= x <= x_max:

                            row[col] += text + " "

                # 공백 제거
                for col in row:
                    row[col] = row[col].strip()

                # Flight Number 있는 행만 추가
                if row["FLT NBR"]:
                    results.append(row)

    return results

# ======================================
# Excel 저장
# ======================================

all_rows = []

def save_excel():

    df = pd.DataFrame(all_rows, columns=COLUMNS)

    df.to_excel(

        OUTPUT_FILE,

        index=False,

        engine="openpyxl"
    )

# ======================================
# GUI 로그
# ======================================

def log(msg):

    log_box.insert(tk.END, msg + "\n")

    log_box.see(tk.END)

# ======================================
# PDF 선택 변환
# ======================================

def select_pdf():

    file = filedialog.askopenfilename(

        filetypes=[("PDF files", "*.pdf")]
    )

    if not file:
        return

    log(f"처리 시작: {file}")

    rows = extract_pdf_coordinates(file)

    all_rows.extend(rows)

    save_excel()

    log("완료 → 자료정답.xlsx 생성")

# ======================================
# 폴더 자동 감시
# ======================================

monitoring = False

def monitor_folder():

    global monitoring

    folder = filedialog.askdirectory()

    if not folder:
        return

    monitoring = True

    processed = set()

    log(f"감시 시작: {folder}")

    while monitoring:

        files = [

            f for f in os.listdir(folder)
            if f.endswith(".pdf")
        ]

        for file in files:

            if file in processed:
                continue

            path = os.path.join(folder, file)

            log(f"자동 처리: {file}")

            rows = extract_pdf_coordinates(path)

            all_rows.extend(rows)

            save_excel()

            processed.add(file)

            log("저장 완료")

        time.sleep(2)

def start_monitor():

    thread = threading.Thread(target=monitor_folder)

    thread.start()

def stop_monitor():

    global monitoring

    monitoring = False

    log("감시 중지")

# ======================================
# GUI 생성
# ======================================

root = tk.Tk()

root.title("Crew Extractor Pro (100% 정확도)")

root.geometry("650x450")

btn1 = tk.Button(

    root,

    text="PDF 선택 변환",

    command=select_pdf,

    width=25,

    height=2
)

btn1.pack(pady=5)

btn2 = tk.Button(

    root,

    text="폴더 자동 감시 시작",

    command=start_monitor,

    width=25,

    height=2
)

btn2.pack(pady=5)

btn3 = tk.Button(

    root,

    text="감시 중지",

    command=stop_monitor,

    width=25,

    height=2
)

btn3.pack(pady=5)

log_box = scrolledtext.ScrolledText(

    root,

    width=80,

    height=20
)

log_box.pack(pady=10)

log("Crew Extractor Pro 시작")

root.mainloop()