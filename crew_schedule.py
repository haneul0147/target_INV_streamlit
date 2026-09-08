import pdfplumber
import pandas as pd
import re

def extract_ciq_schedule(pdf_path: str) -> pd.DataFrame:
    records = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text(layout=True)
            if not text:
                continue

            lines = text.split("\n")
            i = 0

            while i < len(lines):
                line = lines[i]

                # ── PAX 편 감지 ──
                pax_header = re.match(
                    r"PAX\s+([A-Z0-9]+)\s+(.+?)\s+(ETA|ETD)\s+(\d{2}:\d{2})\s*L?",
                    line.strip()
                )
                if pax_header:
                    flt_no       = pax_header.group(1)
                    route_hotel  = pax_header.group(2).strip()
                    eta_etd      = pax_header.group(3)
                    arr_dep_time = pax_header.group(4)

                    crew_names  = []
                    segment     = ""
                    pickup_time = ""

                    for j in range(i + 1, min(i + 5, len(lines))):
                        next_line = lines[j].strip()

                        seg_match = re.search(r"\bI\s+([A-Z]{3}-[A-Z]{3})\b", next_line)
                        if seg_match and not segment:
                            segment = seg_match.group(1)

                        pickup_match = re.findall(r"(\d{2}:\d{2})L", next_line)
                        if pickup_match and not pickup_time:
                            pickup_time = pickup_match[0]

                        crew_match = re.findall(
                            r"(?:CAPT|F/O|RF/O|DHD)\s*:\s*([A-Z][A-Z\s\.\-]+?)(?:\s{2,}|$)",
                            next_line
                        )
                        crew_names.extend([c.strip() for c in crew_match])

                        if re.match(r"^(PAX|FX)\s", next_line):
                            break

                    time_value = pickup_time if pickup_time else arr_dep_time

                    for crew in crew_names:
                        records.append({
                            "편명":         flt_no,
                            "승무원 이름":   crew,
                            "픽업/도착시간": time_value,
                            "도착_출발시간": f"{eta_etd} {arr_dep_time}",
                            "구간(G/T)":    route_hotel,
                        })

                    i += 1
                    continue

                # ── FX 편 감지 ──
                fx_header = re.match(
                    r"FX\s+(\S+)\s+CAPT\s*:\s*(.+?)\s{2,}(.+?)\s+(ETA|ETD)\s+(\d{2}:\d{2})\s*L?",
                    line.strip()
                )
                if fx_header:
                    flt_no       = fx_header.group(1)
                    capt_name    = fx_header.group(2).strip()
                    route_hotel  = fx_header.group(3).strip()
                    eta_etd      = fx_header.group(4)
                    arr_dep_time = fx_header.group(5)

                    crew_names  = [capt_name]
                    pickup_time = ""

                    for j in range(i + 1, min(i + 6, len(lines))):
                        next_line = lines[j].strip()

                        pickup_match = re.findall(r"(\d{2}:\d{2})L", next_line)
                        if pickup_match and not pickup_time:
                            pickup_time = pickup_match[0]

                        crew_match = re.findall(
                            r"(?:F/O|RF/O|DHD)\s*:\s*([A-Z][A-Z\s\.\-]+?)(?:\s{2,}|$)",
                            next_line
                        )
                        crew_names.extend([c.strip() for c in crew_match])

                        if re.match(r"^(PAX|FX)\s", next_line):
                            break

                    time_value = pickup_time if pickup_time else arr_dep_time

                    for crew in crew_names:
                        records.append({
                            "편명":         flt_no,
                            "승무원 이름":   crew,
                            "픽업/도착시간": time_value,
                            "도착_출발시간": f"{eta_etd} {arr_dep_time}",
                            "구간(G/T)":    route_hotel,
                        })

                    i += 1
                    continue

                i += 1

    df = pd.DataFrame(records, columns=["편명", "승무원 이름", "픽업/도착시간", "도착_출발시간", "구간(G/T)"])
    return df


# ── 실행 ──
if __name__ == "__main__":
    pdf_path = "CIQ Daily Activity on 03APR.pdf"

    df = extract_ciq_schedule(pdf_path)

    print(df.to_string(index=False))

    df.to_excel("ciq_schedule.xlsx", index=False)
    print("\n✅ ciq_schedule.xlsx 저장 완료")