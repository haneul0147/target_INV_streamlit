import poplib
import email
import json
import re
import io
from datetime import datetime, timedelta
from pathlib import Path
from email.header import decode_header
from email.utils import parseaddr
from email.utils import parsedate_to_datetime

import pdfplumber


BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "config.json"
STATE_FILE = BASE_DIR / ".pop3_state.json"


MONTH_MAP = {
    "JAN": "01",
    "FEB": "02",
    "MAR": "03",
    "APR": "04",
    "MAY": "05",
    "JUN": "06",
    "JUL": "07",
    "AUG": "08",
    "SEP": "09",
    "OCT": "10",
    "NOV": "11",
    "DEC": "12"
}


def load_config():
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def load_state():
    if not STATE_FILE.exists():
        return {}

    with open(STATE_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def save_state(state):
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def decode_text(value):
    if not value:
        return ""

    result = ""

    for part, encoding in decode_header(value):
        if isinstance(part, bytes):
            result += part.decode(encoding or "utf-8", errors="ignore")
        else:
            result += part

    return result


def safe_filename(filename):
    filename = decode_text(filename).strip()
    filename = re.sub(r'[\\/:*?"<>|]', "_", filename)
    return filename


def get_email_year(msg):
    """
    메일 Date 헤더에서 연도를 가져옵니다.
    """
    date_header = msg.get("Date")

    if not date_header:
        return str(datetime.now().year)

    try:
        dt = parsedate_to_datetime(date_header)
        return str(dt.year)
    except Exception:
        return str(datetime.now().year)


def get_fallback_year(config, msg):
    """
    PDF 내부 DATE에 연도가 없을 때 사용할 기준 연도입니다.
    이 함수는 주석 처리하면 안 됩니다.
    """
    for key in ["target_date_from", "target_date_to"]:
        value = config.get(key)

        if value and re.match(r"20\d{2}-\d{2}-\d{2}", value):
            return value[:4]

    return get_email_year(msg)


def parse_date_text_to_date_info(date_text, fallback_year):
    """
    PDF 본문, 파일명, 메일 제목 등 다양한 형태의 날짜 텍스트를 안전하게 파싱합니다.
    
    지원 형식:
    - 2026-09-04 / 2026.09.04 / 2026/09/04
    - 2026-SEP-04 / 2026.SEP.04
    - 04SEP2026 / 04 SEP 2026 / 04-SEP-2026
    - 04SEP / 04 SEP / 04_SEP (연도 없을 시 fallback_year 적용)
    """
    if not date_text:
        return None

    text = str(date_text).upper().strip()

    # 1) YYYY-MM-DD / YYYY.MM.DD / YYYY/MM/DD (숫자 형태)
    match = re.search(r"(20\d{2})[-./](\d{1,2})[-./](\d{1,2})", text)
    if match:
        year = match.group(1)
        month_str = match.group(2)
        day_str = match.group(3)

        if month_str.isdigit() and day_str.isdigit():
            month_number = f"{int(month_str):02d}"
            day = f"{int(day_str):02d}"

            month_text = "UNKNOWN"
            for key, value in MONTH_MAP.items():
                if value == month_number:
                    month_text = key
                    break

            return {
                "year": year,
                "month_number": month_number,
                "month_text": month_text,
                "day": day,
                "date_key": f"{year}-{month_number}-{day}",
                "month_folder": f"{year}-{month_number}_{month_text}"
            }

    # 2) 2026-SEP-04 / 2026.SEP.04 / 2026 SEP 04
    match = re.search(r"(20\d{2})[-./\s]+([A-Z]{3})[-./\s]+(\d{1,2})", text)
    if match:
        year = match.group(1)
        month_text = match.group(2)
        day = f"{int(match.group(3)):02d}"

        if month_text in MONTH_MAP:
            month_number = MONTH_MAP[month_text]
            return {
                "year": year,
                "month_number": month_number,
                "month_text": month_text,
                "day": day,
                "date_key": f"{year}-{month_number}-{day}",
                "month_folder": f"{year}-{month_number}_{month_text}"
            }

    # 3) 04SEP2026 / 04 SEP 2026 / 04_SEP / 04SEP
    match = re.search(r"(\d{1,2})\s*[-_]?\s*([A-Z]{3})\s*[-_]?\s*(20\d{2})?", text)
    if match:
        day = f"{int(match.group(1)):02d}"
        month_text = match.group(2)
        year = match.group(3) or fallback_year

        if month_text in MONTH_MAP:
            month_number = MONTH_MAP[month_text]
            return {
                "year": year,
                "month_number": month_number,
                "month_text": month_text,
                "day": day,
                "date_key": f"{year}-{month_number}-{day}",
                "month_folder": f"{year}-{month_number}_{month_text}"
            }

    return None


def get_pdf_internal_date_info(pdf_bytes, config, msg):
    """
    첨부 PDF 내부의 DATE 값을 읽어서 날짜 정보를 반환합니다.
    """
    fallback_year = get_fallback_year(config, msg)

    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            if not pdf.pages:
                return None, "PDF 페이지 없음"

            page = pdf.pages[0]
            width = page.width
            height = page.height

            # 오른쪽 상단 DATE 영역 우선 확인
            crop_box = (
                width * 0.55,
                0,
                width,
                height * 0.25
            )

            cropped = page.crop(crop_box)
            top_right_text = cropped.extract_text() or ""

            date_info = parse_date_text_to_date_info(
                top_right_text,
                fallback_year
            )

            if date_info:
                return date_info, top_right_text

            # 실패하면 전체 페이지 텍스트에서 다시 확인
            full_text = page.extract_text() or ""

            date_info = parse_date_text_to_date_info(
                full_text,
                fallback_year
            )

            if date_info:
                return date_info, full_text[:500]

            return None, top_right_text or full_text[:500]

    except Exception as e:
        return None, f"PDF 내부 DATE 추출 오류: {e}"


def parse_date_key(date_key):
    try:
        return datetime.strptime(date_key, "%Y-%m-%d")
    except Exception:
        return None


def is_date_in_target_range(date_key, config):
    """
    date_key가 target_date_from ~ target_date_to 사이인지 확인합니다.
    """
    current_date = parse_date_key(date_key)

    if not current_date:
        return False

    target_from = config.get("target_date_from")
    target_to = config.get("target_date_to")

    if target_from:
        from_date = datetime.strptime(target_from, "%Y-%m-%d")
        if current_date < from_date:
            return False

    if target_to:
        to_date = datetime.strptime(target_to, "%Y-%m-%d")
        if current_date > to_date:
            return False

    return True

def is_older_than_target_from(date_key, config):
    """
    PDF 내부 날짜가 target_date_from보다 과거인지 확인합니다.
    예:
    target_date_from = 2026-07-01
    date_key = 2026-06-30
    → True
    """
    current_date = parse_date_key(date_key)

    if not current_date:
        return False

    target_from = config.get("target_date_from")

    if not target_from:
        return False

    from_date = datetime.strptime(target_from, "%Y-%m-%d")

    return current_date < from_date

def get_expected_date_keys(config):
    """
    target_date_from ~ target_date_to 사이의 날짜 목록을 만듭니다.
    """
    target_from = config.get("target_date_from")
    target_to = config.get("target_date_to")

    if not target_from or not target_to:
        return []

    start_date = datetime.strptime(target_from, "%Y-%m-%d")
    end_date = datetime.strptime(target_to, "%Y-%m-%d")

    result = []
    current = start_date

    while current <= end_date:
        result.append(current.strftime("%Y-%m-%d"))
        current += timedelta(days=1)

    return result


def email_matches(msg, config):
    sender_raw = decode_text(msg.get("From", ""))
    sender_email = parseaddr(sender_raw)[1].lower()
    subject = decode_text(msg.get("Subject", "")).lower()

    target_senders = [s.lower() for s in config.get("target_senders", [])]
    subject_keywords = [k.lower() for k in config.get("subject_keywords", [])]

    sender_ok = True
    subject_ok = True

    if target_senders:
        sender_ok = any(
            target in sender_email or target in sender_raw.lower()
            for target in target_senders
        )

    if subject_keywords:
        subject_ok = any(keyword in subject for keyword in subject_keywords)

    return sender_ok and subject_ok


def extract_pdf_attachments(msg, config):
    attachments = []

    attachment_include_keywords = [
        k.lower() for k in config.get("attachment_include_keywords", [])
    ]

    attachment_exclude_keywords = [
        k.lower() for k in config.get("attachment_exclude_keywords", [])
    ]

    for part in msg.walk():
        if part.get_content_maintype() == "multipart":
            continue

        filename = part.get_filename()

        if not filename:
            continue

        filename = safe_filename(filename)
        lower_filename = filename.lower()

        # PDF 확장자만 저장
        if not lower_filename.endswith(".pdf"):
            continue

        # include 키워드가 있으면 해당 파일명만 허용
        if attachment_include_keywords:
            if not any(keyword in lower_filename for keyword in attachment_include_keywords):
                print(f"대상 PDF 아님: {filename}")
                continue

        # exclude 키워드가 있으면 제외
        if attachment_exclude_keywords:
            if any(keyword in lower_filename for keyword in attachment_exclude_keywords):
                print(f"제외 PDF 파일명: {filename}")
                continue

        content_type = part.get_content_type().lower()

        # 일부 메일 서버는 PDF도 application/octet-stream으로 보내는 경우가 있어 둘 다 허용
        if content_type not in ["application/pdf", "application/octet-stream"]:
            print(f"PDF MIME 타입 제외: {content_type} / {filename}")
            continue

        payload = part.get_payload(decode=True)

        if payload:
            attachments.append({
                "filename": filename,
                "content": payload
            })

    return attachments


def save_attachments(attachments, save_dir):
    saved_files = []

    for attachment in attachments:
        filepath = save_dir / attachment["filename"]

        counter = 1
        original_filepath = filepath

        while filepath.exists():
            filepath = original_filepath.with_name(
                f"{original_filepath.stem}_{counter}{original_filepath.suffix}"
            )
            counter += 1

        with open(filepath, "wb") as f:
            f.write(attachment["content"])

        saved_files.append(str(filepath))

    return saved_files


def connect_pop3(config):
    host = config["pop3_host"]
    port = config.get("pop3_port", 110)
    use_ssl = config.get("use_ssl", False)
    timeout = config.get("timeout", 120)

    if use_ssl:
        server = poplib.POP3_SSL(host, port, timeout=timeout)
    else:
        server = poplib.POP3(host, port, timeout=timeout)

    server.user(config["email"])
    server.pass_(config["password"])

    return server


def clear_existing_files_for_date(folder, date_key):
    """
    같은 날짜의 기존 PDF만 삭제합니다.
    예: date_key = 2026-07-10
    삭제 대상: 2026-07-10_*.pdf
    """
    folder.mkdir(parents=True, exist_ok=True)

    for file in folder.glob(f"{date_key}_*.pdf"):
        if file.is_file():
            file.unlink()


def main():
    config = load_config()
    state = load_state()

    save_base_dir = Path(config["save_dir"])
    max_recent_emails = config.get("max_recent_emails", 1000)

    # config에 있을 때만 제한합니다.
    # 없으면 target_date_from ~ target_date_to 범위를 기준으로 계속 찾습니다.
    max_dates_to_save = config.get("max_dates_to_save")

    print("카페24 POP3 메일 서버 연결 중...")

    server = connect_pop3(config)

    message_count, mailbox_size = server.stat()

    if message_count == 0:
        print("메일함에 메일이 없습니다.")
        server.quit()
        return

    print(f"메일함 메일 수: {message_count}")

    # POP3는 보통 1번이 오래된 메일, 마지막 번호가 최신 메일입니다.
    start_no = max(1, message_count - max_recent_emails + 1)
    message_numbers = range(message_count, start_no - 1, -1)

    latest_by_date = {}
    expected_dates = get_expected_date_keys(config)
    
    older_date_hits = set()
    stop_after_older_dates_count = config.get("stop_after_older_dates_count", 7)
    stop_all_search = False


    for msg_no in message_numbers:
        try:
            uidl_response = server.uidl(msg_no)
            uidl = uidl_response.decode(errors="ignore").split()[2]
        except Exception:
            uidl = str(msg_no)

        response, lines, octets = server.retr(msg_no)
        raw_email = b"\n".join(lines)
        msg = email.message_from_bytes(raw_email)

        subject = decode_text(msg.get("Subject", ""))

        if not email_matches(msg, config):
            continue

        pdf_attachments = extract_pdf_attachments(msg, config)

        if not pdf_attachments:
            continue

        for attachment in pdf_attachments:
            date_info, date_raw_text = get_pdf_internal_date_info(
                attachment["content"],
                config,
                msg
            )

            fallback_year = get_fallback_year(config, msg)

            # 1차 보완: PDF 본문 실패 시 파일명(Airman on 04SEP.pdf)에서 날짜 추출
            if not date_info:
                date_info = parse_date_text_to_date_info(attachment["filename"], fallback_year)
                if date_info:
                    date_raw_text = f"파일명 추출: {attachment['filename']}"

            # 2차 보완: 파일명도 실패 시 메일 제목에서 날짜 추출
            if not date_info:
                date_info = parse_date_text_to_date_info(subject, fallback_year)
                if date_info:
                    date_raw_text = f"메일 제목 추출: {subject}"

            if not date_info:
                print(f"날짜 추출 실패로 제외: {subject} / {attachment['filename']}")
                print(f"추출 원문: {date_raw_text}")
                continue

            date_key = date_info["date_key"]

            if not date_key or "unknown" in date_key.lower():
                print(f"날짜 추출 실패로 제외: {subject} / {attachment['filename']}")
                continue

        # target_date_from보다 과거 날짜가 나오면 카운트
        if is_older_than_target_from(date_key, config):
            older_date_hits.add(date_key)

            print(
                f"대상 시작일보다 과거 날짜 발견 "
                f"({len(older_date_hits)}/{stop_after_older_dates_count}): "
                f"{date_key} / {subject} / {attachment['filename']}"
            )

            if stop_after_older_dates_count and len(older_date_hits) >= stop_after_older_dates_count:
                print(f"과거 날짜 {stop_after_older_dates_count}개 이상 확인되어 검색을 중단합니다.")
                stop_all_search = True
                break

            # 아직 7개 미만이면 이 PDF만 제외하고 다음 첨부/메일로 계속
            continue

        # target_date_to보다 최신 날짜는 제외하고 계속
        if not is_date_in_target_range(date_key, config):
            print(f"날짜 범위 밖이라 제외: {date_key} / {subject} / {attachment['filename']}")
            continue

        # 같은 날짜는 최신 PDF 1개만 사용
        if date_key in latest_by_date:
            print(f"이미 찾은 날짜라 제외: {date_key} / {subject} / {attachment['filename']}")
            continue

        latest_by_date[date_key] = {
            "msg_no": msg_no,
            "uidl": uidl,
            "message": msg,
            "attachments": [attachment],
            "date_info": date_info,
            "date_raw_text": date_raw_text
        }

        print(f"저장 후보 발견: {date_key} / {subject} / {attachment['filename']}")

        if max_dates_to_save and len(latest_by_date) >= max_dates_to_save:
            print(f"최대 저장 날짜 수 도달: {max_dates_to_save}")
            stop_all_search = True
            break

        if expected_dates and all(date in latest_by_date for date in expected_dates):
            print("대상 날짜를 모두 찾았습니다.")
            stop_all_search = True
            break

        if stop_all_search:
            break    
            
        # target_date_to보다 최신 날짜는 제외하고 계속 진행합니다.
        # 예: 7월 1~10일 찾는데 7월 15일이 나오는 경우
        if not is_date_in_target_range(date_key, config):
            print(f"날짜 범위 밖이라 제외: {date_key} / {subject} / {attachment['filename']}")
            continue

        # 같은 날짜는 최신 PDF 1개만 사용합니다.
        if date_key in latest_by_date:
            print(f"이미 찾은 날짜라 제외: {date_key} / {subject} / {attachment['filename']}")
            continue

        latest_by_date[date_key] = {
            "msg_no": msg_no,
            "uidl": uidl,
            "message": msg,
            "attachments": [attachment],
            "date_info": date_info,
            "date_raw_text": date_raw_text
        }

        print(f"저장 후보 발견: {date_key} / {subject} / {attachment['filename']}")

        if max_dates_to_save and len(latest_by_date) >= max_dates_to_save:
            print(f"최대 저장 날짜 수 도달: {max_dates_to_save}")
            break

        if expected_dates and all(date in latest_by_date for date in expected_dates):
            print("대상 날짜를 모두 찾았습니다.")
            break

        if max_dates_to_save and len(latest_by_date) >= max_dates_to_save:
            break

        if expected_dates and all(date in latest_by_date for date in expected_dates):
            break

    if expected_dates:
        missing_dates = [date for date in expected_dates if date not in latest_by_date]

        if missing_dates:
            print("찾지 못한 날짜:")
            for date in missing_dates:
                print(f"- {date}")
        else:
            print("대상 날짜를 모두 찾았습니다.")

    if not latest_by_date:
        print("조건에 맞는 PDF 첨부 메일을 찾지 못했습니다.")
        print("기존 로컬 파일은 유지합니다.")
        server.quit()
        return

    all_saved_files = []

    for date_key, item in latest_by_date.items():
        msg = item["message"]
        attachments = item["attachments"]
        date_info = item["date_info"]

        subject = decode_text(msg.get("Subject", ""))
        sender = decode_text(msg.get("From", ""))

        month_save_dir = save_base_dir / date_info["month_folder"]
        month_save_dir.mkdir(parents=True, exist_ok=True)

        if config.get("delete_old_files_when_new_pdf_found", True):
            clear_existing_files_for_date(month_save_dir, date_key)
            print(f"같은 날짜 기존 파일 삭제 완료: {date_key}")

        renamed_attachments = []

        for attachment in attachments:
            renamed_attachments.append({
                "filename": f"{date_key}_{attachment['filename']}",
                "content": attachment["content"]
            })

        saved_files = save_attachments(renamed_attachments, month_save_dir)
        all_saved_files.extend(saved_files)

        print(f"저장 완료: {date_key}")
        print(f"메일 제목: {subject}")
        print(f"보낸 사람: {sender}")

        if "date_state" not in state:
            state["date_state"] = {}

        state["date_state"][date_key] = {
            "last_saved_uidl": item["uidl"],
            "last_subject": subject,
            "last_sender": sender,
            "pdf_internal_date_text": item.get("date_raw_text", ""),
            "saved_files": saved_files
        }

    save_state(state)

    print("전체 PDF 저장 완료")

    for file in all_saved_files:
        print(file)

    server.quit()


if __name__ == "__main__":
    main()