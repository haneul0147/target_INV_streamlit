import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from paddleocr import PaddleOCR
from pdf2image import convert_from_path

ocr = PaddleOCR(use_angle_cls=True, lang='en', show_log=False)

OUTPUT_FOLDER = "output"
LOG_FOLDER = "logs"

def log(message):

    os.makedirs(LOG_FOLDER, exist_ok=True)

    with open("logs/log.txt", "a", encoding="utf-8") as f:
        f.write(message + "\n")

def process_image(image_path):

    result = ocr.ocr(image_path)

    lines = []

    if result and result[0]:

        for line in result[0]:
            text = line[1][0]
            lines.append(text)

    return lines

def parse_data(lines):

    data = []

    for line in lines:

        flight_match = re.search(r'[A-Z]{2,3}\d{1,4}', line)
        time_match = re.search(r'\d{1,2}:\d{2}', line)
        reg_match = re.search(r'N\d+[A-Z]+', line)

        flight = flight_match.group() if flight_match else ""
        time_val = time_match.group() if time_match else ""
        aircraft = reg_match.group() if reg_match else ""

        if flight:

            data.append({
                "Flight": flight,
                "Time": time_val,
                "Aircraft": aircraft
            })

    return data

def save_excel(data, filename):

    os.makedirs(OUTPUT_FOLDER, exist_ok=True)

    df = pd.DataFrame(data)

    path = f"{OUTPUT_FOLDER}/{filename}.xlsx"

    df.to_excel(path, index=False)

    return path

def convert_file():

    file_path = filedialog.askopenfilename(
        filetypes=[("PDF files", "*.pdf"), ("Image files", "*.jpg *.png")]
    )

    if not file_path:
        return

    status_label.config(text="변환 중...")

    try:

        all_data = []

        if file_path.endswith(".pdf"):

            images = convert_from_path(file_path)

            for i, image in enumerate(images):

                temp = f"temp_{i}.png"

                image.save(temp)

                lines = process_image(temp)

                data = parse_data(lines)

                all_data.extend(data)

                os.remove(temp)

        else:

            lines = process_image(file_path)

            all_data = parse_data(lines)

        filename = os.path.basename(file_path).split(".")[0]

        excel_path = save_excel(all_data, filename)

        status_label.config(text="완료")

        messagebox.showinfo("완료", f"Excel 저장됨:\n{excel_path}")

    except Exception as e:

        status_label.config(text="오류 발생")

        messagebox.showerror("오류", str(e))


# GUI 생성

root = tk.Tk()

root.title("Schedule OCR Converter")
root.geometry("400x200")

btn = tk.Button(root, text="파일 선택 및 변환", command=convert_file, height=2)
btn.pack(pady=20)

status_label = tk.Label(root, text="대기중")
status_label.pack(pady=10)

root.mainloop()

