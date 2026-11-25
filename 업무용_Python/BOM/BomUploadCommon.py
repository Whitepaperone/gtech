from __future__ import annotations

# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[1]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

from dataclasses import dataclass
from typing import Any
from openpyxl.styles import PatternFill
from ERPPartsDb import normalize_part_lookup

OUTPUT_SHEET_NAME = "BOM업로드"
OUTPUT_HEADERS = ["모품목", "자품목", "PARENTQTY", "수량", "단위"]
MISSING_QTY_FILL = PatternFill(fill_type="solid", fgColor="FF0000")
MISSING_ERP_FILL = PatternFill(fill_type="solid", fgColor="FFC7CE")
HEADER_FILL = PatternFill(fill_type="solid", fgColor="D9EAF7")
RAW_MATERIAL_SUPPLIERS = {
    "주식회사 차세대산업",
    "(주)한국라디에터",
    "㈜한국라디에터",
}
INHOUSE_RAW_MATERIAL_NAMES = {"PLATE", "TUBE"}
INHOUSE_RAW_MATERIAL_PREFIXES = ("FIN",)
FIXED_PART_VALUES = {
    "NZ000030": (0.01, "ROLL"),
    "NZ001274": (0.01, "ROLL"),
}


@dataclass
class BomUploadRow:
    parent_part: str
    child_part: str
    parent_qty: int
    quantity: float
    unit: str
    needs_quantity: bool
    is_registered_in_erp: bool = True
    is_raw_material_placeholder: bool = False


def split_path(path: str) -> list[str]:
    return [part.strip() for part in str(path or "").split(">") if part.strip()]


def numeric_level(item: Any) -> int | None:
    try:
        return int(float(item.level))
    except (TypeError, ValueError):
        return None


def unit_for_part(part_number: str) -> str:
    normalized_part = normalize_part_lookup(part_number)
    if normalized_part in FIXED_PART_VALUES:
        return FIXED_PART_VALUES[normalized_part][1]
    return "kg" if normalized_part.startswith("J") else "EA"


def quantity_for_part(part_number: str, quantity: Any) -> float:
    normalized_part = normalize_part_lookup(part_number)
    if normalized_part in FIXED_PART_VALUES:
        return FIXED_PART_VALUES[normalized_part][0]
    return float(quantity or 0)


def normalize_supplier_name(value: str) -> str:
    return (
        str(value or "")
        .strip()
        .replace(" ", "")
        .replace("　", "")
        .replace("㈜", "(주)")
    )


def needs_raw_material_placeholder(child_part: str, erp_parts: dict[str, dict[str, str]] | None) -> bool:
    if not erp_parts:
        return False

    part_info = erp_parts.get(normalize_part_lookup(child_part))
    if not part_info:
        return False

    category = str(part_info.get("category", "")).strip()
    supplier = normalize_supplier_name(part_info.get("supplier", ""))
    target_suppliers = {normalize_supplier_name(value) for value in RAW_MATERIAL_SUPPLIERS}
    return category == "부품" and supplier in target_suppliers


def normalize_item_name(value: str) -> str:
    return str(value or "").strip().upper().replace(" ", "")


def needs_inhouse_raw_material_placeholder(child_part: str, erp_parts: dict[str, dict[str, str]] | None) -> bool:
    if not erp_parts:
        return False

    part_info = erp_parts.get(normalize_part_lookup(child_part))
    if not part_info:
        return False

    item_name = normalize_item_name(part_info.get("name", ""))
    return item_name in INHOUSE_RAW_MATERIAL_NAMES or item_name.startswith(INHOUSE_RAW_MATERIAL_PREFIXES)


def append_raw_material_placeholder(rows: list[BomUploadRow], parent_part: str) -> None:
    rows.append(
        BomUploadRow(
            parent_part=parent_part,
            child_part="",
            parent_qty=1,
            quantity="",
            unit="kg",
            needs_quantity=True,
            is_registered_in_erp=True,
            is_raw_material_placeholder=True,
        )
    )


def normalized_path_parts(path: str) -> tuple[str, ...]:
    return tuple(normalize_part_lookup(part) for part in split_path(path) if normalize_part_lookup(part))


def should_keep_changed_row(path_parts: tuple[str, ...], changed_paths: set[tuple[str, ...]]) -> bool:
    parent_path = path_parts[:-1]
    return path_parts in changed_paths or parent_path in changed_paths


def select_only_sheet(workbook, ws) -> None:
    for sheet in workbook.worksheets:
        sheet.sheet_view.tabSelected = False
    ws.sheet_view.tabSelected = True
    workbook.active = workbook.worksheets.index(ws)


def build_upload_rows(items, erp_parts=None, keep=None):
    """ERP용 공통 행 구성. MES 수량에는 ERP 고정 수량/원자재 규칙을 적용하지 않는다."""
    rows = []
    for item in items:
        level = numeric_level(item)
        path_parts = split_path(item.path)
        if (level is not None and level <= 0) or len(path_parts) < 2:
            continue
        if keep is not None and not keep(item, level):
            continue
        child = str(item.part_number or path_parts[-1]).strip()
        if not child:
            continue
        quantity = quantity_for_part(child, item.quantity)
        row = BomUploadRow(parent_part=path_parts[-2], child_part=child, parent_qty=1,
                           quantity=quantity, unit=unit_for_part(child), needs_quantity=quantity == 0,
                           is_registered_in_erp=erp_parts is None or normalize_part_lookup(child) in erp_parts)
        rows.append(row)
        if needs_raw_material_placeholder(child, erp_parts):
            append_raw_material_placeholder(rows, row.parent_part)
        if needs_inhouse_raw_material_placeholder(child, erp_parts):
            append_raw_material_placeholder(rows, child)
    return rows
