import fitz  # PyMuPDF
from tkinter import filedialog, Tk

# 두개의 파일을 merge 하고싶을 때 사용하는 코드로써
# 순서대로 파일을 선택하면 순서에 맞게 합치게 된다 최대 4개의 파일을 합칠 수 있는 상황

def merge_pdfs_one_by_one():
    root = Tk()
    root.withdraw()

    selected_files = []
    
    # 순서대로 팝업을 띄우기 위한 이름 목록 (최대 3개)
    ordinals = ["첫 번째(1번)", "두 번째(2번)", "세 번째(3번)"]

    print("=== PDF 파일 순차 선택 시작 ===")

    for i in range(3):
        # 1번째, 2번째, 3번째 순서에 맞게 안내 문구 표시
        title_text = f"{ordinals[i]} PDF 파일을 선택하세요 (취소 시 여기까지 선택한 파일만 합침)"
        
        file_path = filedialog.askopenfilename(
            title=title_text,
            filetypes=[("PDF files", "*.pdf")]
        )

        # 사용자가 창에서 [취소]를 누른 경우
        if not file_path:
            print(f"-> {ordinals[i]} 파일 선택이 취소(종료)되었습니다.")
            break
            
        selected_files.append(file_path)
        print(f"[{i+1}번 파일 선택됨]: {file_path}")

    # 최소 2개 이상의 파일이 선택되었는지 확인
    if len(selected_files) < 2:
        print("\n❌ PDF를 합치려면 최소 2개 이상의 파일을 선택해야 합니다.")
        return

    # PDF 병합 작업 실행
    merged_doc = fitz.open()

    print("\n[최종 합쳐질 순서]")
    for idx, path in enumerate(selected_files, 1):
        print(f" {idx}번 페이지 그룹: {path}")
        doc = fitz.open(path)
        merged_doc.insert_pdf(doc)
        doc.close()

    # 저장 파일명 생성 (첫 번째 선택한 파일 이름 뒤에 _merged.pdf 붙이기)
    output_path = selected_files[0].rsplit(".", 1)[0] + "_merged.pdf"
    
    merged_doc.save(output_path)
    merged_doc.close()

    print(f"\n✅ 완료! {len(selected_files)}개 파일이 순서대로 합쳐졌습니다.")
    print(f"저장 위치: {output_path}")

# 실행
merge_pdfs_one_by_one()