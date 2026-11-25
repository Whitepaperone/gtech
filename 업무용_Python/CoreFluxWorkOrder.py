# -*- coding: utf-8 -*-
from __future__ import annotations

import math
import re
import subprocess
import sys
import sqlite3
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from common.CommonUtils import select_dates
from common.WorkCalendar import connect, read_overrides, next_workday
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


REQUIRED_HEADERS = ("품번", "거래처명", "잔량", "납품요청일")
WORKPLACE = "CORE부품"
TEAM_RULES = (
    ("TUBEASSY", "TUBE ASSY"),
    ("INNERFIN", "INNER FIN"),
    ("TUBEPLATE", "TUBE PLATE절단"),
)


def normalized_text(value: Any) -> str:
    """비교할 때 공백, 밑줄, 하이픈 및 대소문자 차이를 무시한다."""
    return re.sub(r"[\s_\-]+", "", str(value or "")).upper()


def normalize_header(value: Any) -> str:
    """헤더의 공백, 줄바꿈 및 흔한 구분 기호 차이를 제거한다."""
    return re.sub(r"[^0-9A-Za-z가-힣]+", "", str(value or "")).strip()


def classify_supplier(value: Any) -> str | None:
    supplier = normalized_text(value)
    if "지텍" not in supplier:
        return None
    for keyword, team in TEAM_RULES:
        if keyword in supplier:
            return team
    return None


def parse_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if value is None:
        return None

    text = str(value).strip()
    if not text:
        return None
    text = re.sub(r"\s+.*$", "", text)
    for fmt in ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d", "%Y%m%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def parse_quantity(value: Any) -> float | int | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        text = str(value).strip().replace(",", "")
        if not text:
            return None
        try:
            number = float(text)
        except ValueError:
            return None
    if not math.isfinite(number):
        return None
    return int(number) if number.is_integer() else number


def format_part_number(value: Any) -> str:
    part = str(value or "").strip()
    if part.upper().startswith("S-"):
        return part
    return f"S-{part}" if part else ""


def header_key(value: Any) -> str | None:
    name = normalize_header(value)
    if not name:
        return None
    # 정확히 일치하거나 '품번/품명', '거래처명(Supplier)' 같은 복합 헤더를 허용한다.
    for wanted in REQUIRED_HEADERS:
        if name == wanted or wanted in name:
            return wanted
    return None


def find_header_row(ws, search_rows: int = 200) -> tuple[int, dict[str, int]]:
    wanted = set(REQUIRED_HEADERS)
    last_row = min(ws.max_row, search_rows)
    for row_no in range(1, last_row + 1):
        found: dict[str, int] = {}
        found_rows: dict[str, int] = {}
        # 병합되거나 2~3단 헤더인 경우를 위해 현재 행부터 아래 2개 행을 함께 본다.
        for scan_row in range(row_no, min(row_no + 2, last_row) + 1):
            for cell in ws[scan_row]:
                key = header_key(cell.value)
                if key and key not in found:
                    found[key] = cell.column
                    found_rows[key] = scan_row
        if wanted.issubset(found):
            return max(found_rows.values()), found
    raise ValueError(
        f"시트 '{ws.title}'의 첫 200행에서 필수 헤더를 찾지 못했습니다: "
        + ", ".join(REQUIRED_HEADERS)
    )


def read_orders(input_path: str | Path):
    # 일부 ERP 내보내기 파일은 워크시트 사용 범위를 C열까지만 잘못 기록한다.
    # read_only=True에서는 그 범위를 신뢰해 K/O/W열을 읽지 못하므로 일반 모드로 연다.
    workbook = load_workbook(input_path, data_only=True, read_only=False)
    errors = defaultdict(int)
    totals: defaultdict[tuple[str, str, date], float] = defaultdict(float)
    matched_rows = 0
    source_rows = 0
    sheet_name = ""

    try:
        target = None
        for ws in workbook.worksheets:
            try:
                header_row, columns = find_header_row(ws)
                target = (ws, header_row, columns)
                break
            except ValueError:
                continue
        if target is None:
            raise ValueError(
                "모든 시트를 확인했지만 필수 헤더를 찾지 못했습니다: "
                + ", ".join(REQUIRED_HEADERS)
            )

        ws, header_row, columns = target
        sheet_name = ws.title
        for row_no in range(header_row + 1, ws.max_row + 1):
            source_rows += 1
            supplier = ws.cell(row_no, columns["거래처명"]).value
            team = classify_supplier(supplier)
            if team is None:
                continue

            part_value = ws.cell(row_no, columns["품번"]).value
            part = format_part_number(part_value)
            due = parse_date(ws.cell(row_no, columns["납품요청일"]).value)
            quantity = parse_quantity(ws.cell(row_no, columns["잔량"]).value)
            if not part:
                errors["품번 없음"] += 1
                continue
            if due is None:
                errors["납품요청일 오류"] += 1
                continue
            if quantity is None:
                errors["잔량 오류"] += 1
                continue

            totals[(part, team, due)] += quantity
            matched_rows += 1
    finally:
        workbook.close()

    if not totals:
        raise ValueError(
            "변환할 행이 없습니다. 거래처명이 지텍_Tube Assy, 지텍_Inner Fin, "
            "지텍_Tube Plate 중 하나인지 확인해 주세요."
        )
    return totals, {
        "sheet": sheet_name,
        "source_rows": source_rows,
        "matched_rows": matched_rows,
        "skipped": dict(errors),
    }


def write_work_order(output_path: str | Path, totals) -> tuple[int, int]:
    dates = sorted({due for _, _, due in totals})
    items = sorted({(part, team) for part, team, _ in totals}, key=lambda x: (x[1], x[0]))

    wb = Workbook()
    ws = wb.active
    ws.title = "작업지시"
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(3 + len(dates))}{1 + len(items)}"

    headers: list[Any] = ["품번", "작업장명", "작업반명", *dates]
    ws.append(headers)
    for part, team in items:
        ws.append([part, WORKPLACE, team, *[totals.get((part, team, due), None) for due in dates]])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    for cell in ws[1][3:]:
        cell.number_format = "yyyy-mm-dd"
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 14
    for col in range(4, 4 + len(dates)):
        ws.column_dimensions[get_column_letter(col)].width = 12
    ws.row_dimensions[1].height = 24

    wb.save(output_path)
    return len(items), len(dates)


def convert(input_path: str | Path, output_path: str | Path) -> dict[str, Any]:
    totals, summary = read_orders(input_path)
    item_count, date_count = write_work_order(output_path, totals)
    summary.update(item_count=item_count, date_count=date_count, output=str(output_path))
    return summary



def make_flux_totals(totals, overrides, prefix):
    if not prefix.strip():
        raise ValueError('플럭스 품번 접두어를 입력하세요.')
    result = defaultdict(float)
    for (part, team, due), quantity in totals.items():
        if team != 'TUBE PLATE절단':
            continue
        if not part.upper().startswith('S-'):
            raise ValueError(f'S- 접두어가 없는 품번입니다: {part}')
        result[(prefix.strip() + part[2:], 'TUBE PLATE FLUX', next_workday(due, overrides))] += quantity
    return result


def main():
    db = connect()
    root = tk.Tk()
    root.title('CORE부품 전체 작지 후보')
    root.geometry('780x580')
    prefix = tk.StringVar(value=(db.execute("SELECT value FROM settings WHERE key='prefix'").fetchone() or ('FL-',))[0])
    frame = ttk.Frame(root, padding=12)
    frame.pack(fill='both', expand=True)
    ttk.Label(frame, text='기존 CORE부품 작지와 다음 근무일의 도포 작지를 함께 생성합니다.').pack(anchor='w', pady=8)
    settings = ttk.Frame(frame)
    settings.pack(fill='x', pady=8)
    ttk.Label(settings, text='도포 품번 접두어 (S- 대체)').pack(side='left')
    ttk.Entry(settings, textvariable=prefix, width=12).pack(side='left', padx=8)
    ttk.Label(frame, text='주말은 기본 휴일입니다. 휴일과 특근일은 달력 관리에서 설정하세요.').pack(anchor='w', pady=8)
    def generate():
        source = filedialog.askopenfilename(title='구매발주현황상세 선택', filetypes=[('Excel', '*.xlsx *.xlsm')])
        if not source: return
        output = filedialog.asksaveasfilename(title='CORE부품 전체 작지 후보 저장', defaultextension='.xlsx', initialfile='CORE부품_전체작지후보.xlsx', filetypes=[('Excel', '*.xlsx')])
        if not output: return
        try:
            if Path(source).resolve() == Path(output).resolve():
                raise ValueError('원본 파일과 다른 이름으로 저장하세요.')
            db.execute("INSERT OR REPLACE INTO settings(key,value) VALUES ('prefix',?)", (prefix.get().strip(),)); db.commit()
            overrides = read_overrides(db)
            totals, info = read_orders(source)
            converted = make_flux_totals(totals, overrides, prefix.get())
            combined = defaultdict(float, totals)
            for key, quantity in converted.items():
                if key in totals:
                    raise ValueError(f'기존 작지와 도포 작지의 품번/작업반/날짜가 중복됩니다: {key}')
                combined[key] += quantity
            items, dates = write_work_order(output, combined)
            skipped = sum(info['skipped'].values())
            messagebox.showinfo('후보 생성 완료', f'품번/작업반 {items}개, 날짜 {dates}개\n원본 반영 {info["matched_rows"]}행, 값 오류 제외 {skipped}행\n\n납품요청일 기준 다음 근무일입니다. 품번과 작업반의 MES 등록 여부를 확인한 뒤 사용하세요.\n\n{output}')
        except Exception as exc:
            messagebox.showerror('생성 실패', str(exc))
    ttk.Button(frame, text='구매발주 파일로 전체 작지 후보 만들기', command=generate).pack(pady=12)
    def close():
        db.close(); root.destroy()
    root.protocol('WM_DELETE_WINDOW', close)
    root.mainloop()

if __name__ == '__main__':
    main()
