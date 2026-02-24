import os
from pdf2image import convert_from_path
import pytesseract
import cv2
import numpy as np
import pandas as pd
import time
from pdf2image import convert_from_path

# 환경 설정
INPUT_DIR = "input_pdfs"
OUTPUT_DIR = "output_text"
DPI = 300

os.makedirs(INPUT_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# Tesseract 경로 지정
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# Poppler 경로 지정
POPPLER_PATH = r"D:\poppler\poppler-25.12.0\Library\bin"

COLUMNS = ["FLT NBR", "CREW", "DATE", "VEHICLE", "G/T"]

def preprocess(pil_img):
    img = np.array(pil_img)
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)
    return thresh

def ocr_page(img):
    return pytesseract.image_to_data(
        img,
        lang="eng",
        config="--oem 1 --psm 6",
        output_type=pytesseract.Output.DICT
    )

def extract_lines(data, line_threshold=12):
    words = []
    for i, txt in enumerate(data["text"]):
        if txt.strip():
            words.append({
                "text": txt,
                "x": data["left"][i],
                "y": data["top"][i]
            })

    words.sort(key=lambda w: w["y"])

    lines = []
    for w in words:
        placed = False
        for line in lines:
            if abs(line[0]["y"] - w["y"]) < line_threshold:
                line.append(w)
                placed = True
                break
        if not placed:
            lines.append([w])

    for line in lines:
        line.sort(key=lambda w: w["x"])

    lines.sort(key=lambda l: l[0]["y"])
    return lines

def parse_line_to_row(line):
    parts = line.split()

    if len(parts) < 6:
        return None

    row = {
        "FLT NBR": "",
        "CREW": "",
        "DATE": "",
        "VEHICLE": "",
        "G/T": ""
    }

    row["DATE"] = parts[1]
    row["FLT NBR"] = parts[2]
    row["G/T"] = parts[-1]

    vehicle_candidates = parts[-4:-1]
    row["VEHICLE"] = " ".join(vehicle_candidates)

    crew_candidates = parts[3:-4] if len(parts) > 7 else parts[3:-3]
    row["CREW"] = " ".join(crew_candidates)

    return row

def process_pdf(pdf_path):
    pdf_name = os.path.splitext(os.path.basename(pdf_path))[0]
    pages = convert_from_path(pdf_path, dpi=DPI)

    pdf_rows = []

    for page_num, page in enumerate(pages, start=1):
        img = preprocess(page)
        data = ocr_page(img)
        lines = extract_lines(data)

        for line in lines:
            text_line = " ".join(w["text"] for w in line)

            # 헤더, 빈 줄 제외
            if "NO." in text_line or "DATE" in text_line or text_line.strip() == "":
                continue

            row = parse_line_to_row(text_line)
            if row:
                pdf_rows.append(row)

    print(f"✔ 처리 완료: {pdf_name}")
    return pdf_rows

def main():
    processed_files = set()
    all_rows = []

    print("🔎 PDF 폴더 모니터링 시작 (input_pdfs/)...")
    try:
        while True:
            pdf_files = [
                f for f in os.listdir(INPUT_DIR)
                if f.lower().endswith(".pdf")
                and f not in processed_files
            ]

            if not pdf_files:
                time.sleep(5)  # 5초마다 체크
                continue

            for pdf in pdf_files:
                pdf_path = os.path.join(INPUT_DIR, pdf)
                rows = process_pdf(pdf_path)
                all_rows.extend(rows)
                processed_files.add(pdf)

                # 처리 후 엑셀 저장 (누적)
                df = pd.DataFrame(all_rows, columns=COLUMNS)
                output_excel = os.path.join(OUTPUT_DIR, "ALL_OCR_RESULT.xlsx")
                df.to_excel(output_excel, index=False)
                print(f"📊 현재까지 누적 Excel 저장: {output_excel}")

            time.sleep(5)  # 다음 체크 대기

    except KeyboardInterrupt:
        print("\n⏹️ 모니터링 종료")

if __name__ == "__main__":
    main()