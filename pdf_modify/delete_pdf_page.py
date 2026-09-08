import fitz
from tkinter import filedialog, Tk

# =========================================================
# - 단일 페이지 : 1
# - 여러 페이지 : [1, 3, 5]
# - 범위 지정   : "2-5" 또는 "1, 3, 5-8"

# 스캔하다 잘못 된 페이지를 삭제하고 싶을 때 사용할 수 있는 값
# 페이지를 지정하면 특정 페이지를 없앨 수 있다 원본이 깨지지 않아 파일을 선택하면 된다. 
PAGES_TO_REMOVE = 1


def parse_pages(input_val, total_pages):
    """지정한 변수 값을 파이썬 내부 인덱스(0부터 시작) 집합으로 변환하는 함수"""
    remove_set = set()

    # 1. 단일 숫자 형태 (예: 1)
    if isinstance(input_val, int):
        if 1 <= input_val <= total_pages:
            remove_set.add(input_val - 1)
        return remove_set

    # 2. 리스트 형태 (예: [1, 3, 5])
    if isinstance(input_val, list):
        for item in input_val:
            if isinstance(item, int) and 1 <= item <= total_pages:
                remove_set.add(item - 1)
        return remove_set

    # 3. 문자열 형태 (예: "1, 3, 5-7")
    if isinstance(input_val, str):
        for part in input_val.split(","):
            part = part.strip()
            if not part:
                continue
            if "-" in part:
                try:
                    s, e = map(int, part.split("-"))
                    for p in range(s, e + 1):
                        if 1 <= p <= total_pages:
                            remove_set.add(p - 1)
                except ValueError:
                    continue
            else:
                try:
                    p = int(part)
                    if 1 <= p <= total_pages:
                        remove_set.add(p - 1)
                except ValueError:
                    continue
        return remove_set

    return remove_set


def remove_pages_by_variable():
    # 1. 마우스로 PDF 파일 선택
    root = Tk()
    root.withdraw()

    file_path = filedialog.askopenfilename(
        title="PDF 파일을 선택하세요",
        filetypes=[("PDF files", "*.pdf")]
    )

    if not file_path:
        print("파일 선택이 취소되었습니다.")
        return

    doc = fitz.open(file_path)
    total_pages = len(doc)

    # 2. 설정된 변수값을 파악하여 삭제할 인덱스 계산
    remove_indices = parse_pages(PAGES_TO_REMOVE, total_pages)

    if not remove_indices:
        print("삭제할 페이지가 지정되지 않았거나 잘못된 범위입니다.")
        doc.close()
        return

    if len(remove_indices) >= total_pages:
        print("전체 페이지를 모두 지울 수는 없습니다.")
        doc.close()
        return

    # 3. 지울 페이지를 제외한 남길 페이지 선택
    keep_indices = [p for p in range(total_pages) if p not in remove_indices]
    doc.select(keep_indices)

    # 4. 새 파일명으로 저장 (원본 보존)
    output_path = file_path.rsplit(".", 1)[0] + "_modified.pdf"
    doc.save(output_path)
    doc.close()

    removed_human_pages = sorted([p + 1 for p in remove_indices])
    print(f"완료! 삭제된 페이지: {removed_human_pages}")
    print(f"저장된 파일: {output_path}")


# 실행
remove_pages_by_variable()