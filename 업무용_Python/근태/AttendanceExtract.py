"""근태 XLSX를 읽어 시간 단위 CSV로 추출. 원본은 변경하지 않습니다."""
import argparse
import csv
import math
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timedelta
from pathlib import Path
from decimal import Decimal, ROUND_DOWN

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def truncate_hours(value):
    """소수 셋째 자리부터 버린 일별 확정 시간."""
    return float(Decimal(str(value)).quantize(Decimal('0.01'), rounding=ROUND_DOWN))


def read_rows(path):
    with zipfile.ZipFile(path) as z:
        strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            strings = ["".join(x.itertext()) for x in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS)]
        book = ET.fromstring(z.read("xl/workbook.xml"))
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        for sheet in book.findall("m:sheets/m:sheet", NS):
            rid = sheet.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            target = rels[rid]
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
            headers = None
            for row in ET.fromstring(z.read(target)).findall("m:sheetData/m:row", NS):
                cells = {}
                for c in row:
                    col = "".join(ch for ch in c.get("r", "") if ch.isalpha())
                    v = c.find("m:v", NS)
                    value = v.text if v is not None else ""
                    if c.get("t") == "s":
                        value = strings[int(value)]
                    elif c.get("t") == "inlineStr":
                        value = "".join(c.find("m:is", NS).itertext())
                    cells[col] = value or ""
                if headers is None:
                    if "근무일자" in cells.values():
                        headers = {k: v.strip() for k, v in cells.items() if v.strip()}
                        required = {"근무일자", "근무스케줄", "출근시간", "퇴근시간", "출근판정", "퇴근판정"}
                        if not required.issubset(headers.values()):
                            raise ValueError(f"{sheet.get('name')}: 필수 헤더 누락")
                    continue
                record = {name: cells.get(col, "") for col, name in headers.items()}
                if record.get("근무일자"):
                    yield sheet.get("name"), row.get("r"), record


def clock(value):
    if not value.strip():
        return None
    try:
        dt = datetime.fromisoformat(value.strip())
        return dt.hour * 60 + dt.minute + dt.second / 60
    except ValueError:
        pass
    if ":" in value:
        parts = [float(x) for x in value.split(":")]
        return parts[0] * 60 + parts[1] + (parts[2] / 60 if len(parts) > 2 else 0)
    return (float(value) % 1) * 1440


def overlap(start, end, low, high):
    return max(0, min(end, high) - max(start, low))


def half_hours(minutes):
    return math.floor((minutes + 1 + 1e-7) / 30) / 2


def extract(record, round_hours=True):
    result = {k: record.get(k, "") for k in ("근무일자", "사원번호", "이름", "근무스케줄", "출근시간", "퇴근시간", "출근판정", "퇴근판정")}
    for k in ("지각시간", "정상근무시간", "연장근무시간", "22시이후근무시간", "휴일근무시간", "인정근무시간", "조퇴시간"):
        result[k] = ""
    warnings = []
    holiday_attendance = any(
        token in record.get(field, '').replace(' ', '')
        for field in ('출근판정', '퇴근판정')
        for token in ('휴일출근', '휴일퇴근', '휴일근무'))
    holiday = record.get("근무스케줄", "").strip() != "평일" or holiday_attendance
    absent = "결근" in record.get("출근판정", "")
    start = end = None
    for field in ("출근시간", "퇴근시간"):
        try:
            value = clock(record.get(field, ""))
        except (ValueError, TypeError):
            value = None
            warnings.append(field + " 형식 오류")
        if field == "출근시간":
            start = value
        else:
            end = value
    if absent:
        status = "결근"
        if start is not None or end is not None:
            warnings.append("결근 판정과 출퇴근 기록 불일치")
    elif start is None and end is None and holiday and record.get("출근판정", "").strip() == "휴일":
        status = "휴일(기록 없음)"
    elif start is None or end is None:
        status = "확인 필요"
        if start is None:
            warnings.append("출근 기록 누락")
            if end is not None and not warnings[0].endswith('형식 오류'):
                overtime = half_hours(overlap(1080, end, 1080, 1320))
                night = max(0, end - 1320) / 60
                if overtime > 0:
                    result['연장근무시간'] = overtime
                if night > 0:
                    result['22시이후근무시간'] = night
        if end is None:
            warnings.append("퇴근 기록 누락")
    elif end < start:
        status = "확인 필요"
        warnings.append("퇴근이 출근보다 빠름: 익일 퇴근 여부 확인")
    else:
        start_effective = max(start, 510)
        normal_minutes = overlap(start_effective, end, 510, 1050) - overlap(start_effective, end, 750, 810)
        normal = normal_minutes / 60
        overtime = half_hours(overlap(start_effective, end, 1080, 1320))
        if holiday:
            overtime = half_hours(normal_minutes + overlap(start_effective, end, 1080, 1320))
        late_night = max(0, end - max(start_effective, 1320)) / 60
        late = max(0, start - 510) / 60
        status = "휴일근무" if holiday else "정상"
        if not holiday:
            flags = []
            if start > 510:
                flags.append("지각")
            if end < 1050:
                flags.append("조퇴")
            status = "/".join(flags) or status
        result.update({"지각시간": 0 if holiday else late, "정상근무시간": 0 if holiday else normal,
                       "연장근무시간": overtime, "22시이후근무시간": late_night,
                       "휴일근무시간": normal if holiday else 0,
                       "인정근무시간": (0 if holiday else normal) + overtime + late_night})
        if not holiday and end < 1050:
            result['조퇴시간'] = (overlap(end, 1050, 510, 1050) - overlap(end, 1050, 750, 810)) / 60
    if isinstance(result['지각시간'], (float, int)):
        result['지각외출조퇴시간'] = result['지각시간'] + (result['조퇴시간'] or 0)
        outing = record.get('외출시간', '').strip()
        if outing:
            try:
                result['지각외출조퇴시간'] += clock(outing)/60 if ':' in outing else float(outing)/60
            except (ValueError, TypeError):
                result['지각외출조퇴시간'] = ''
                warnings.append('외출시간 형식 확인 필요')
    else:
        result['지각외출조퇴시간'] = ''
    result["계산판정"] = status
    result["경고"] = "; ".join(warnings)
    return {k: f"{truncate_hours(v):.2f}" if round_hours and isinstance(v, (int, float)) else v for k, v in result.items()}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--output", type=Path, default=Path("outputs/attendance/근태_추출.csv"))
    args = parser.parse_args()
    rows = []
    for sheet, row_number, record in read_rows(args.input):
        output = extract(record)
        output.update({"원본시트": sheet, "원본행": row_number})
        rows.append(output)
    if not rows:
        raise ValueError("근태 데이터가 없습니다")
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with args.output.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    print(f"추출 {len(rows)}건 / 경고 {sum(bool(r['경고']) for r in rows)}건 / {args.output}")


if __name__ == "__main__":
    main()
