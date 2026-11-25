
# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[1]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

import pandas as pd
import re
import sqlite3
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from tkinter import Tk, filedialog, messagebox
from datetime import datetime
from common.CommonUtils import create_progress_window
from common.LocalPaths import local_path
from common.AppConstants import BOM_CONFIG
from SupplierDb import load_suppliers

# =========================
# 설정값
# =========================

BOM_PART_COL = "품번"
BOM_LEVEL_COL = "레벨"

ADJ_PART_COL = "품번"
ADJ_LOT_TYPE_COL = "LOT유형"
ADJ_QTY_COL = "전산수량"

SUP_PART_COL = "품번(코드)"
SUP_NAME_COL = "거래처명"

PLAN_PART_COL_INDEX = int(BOM_CONFIG["plan_part_col_index"])  # F열 (0-based)
PLAN_QTY_COL_INDEX = int(BOM_CONFIG["plan_qty_col_index"])    # BD열 (0-based)

HIGHLIGHT_COL = "__BOM_HIGHLIGHT__"
HIGHLIGHT_PLAN = "plan"
HIGHLIGHT_CHILD = "child"
MES_BOM_DB = local_path("mes_bom_db")
SHARED_COL = "공용 완성품번"


def load_mes_part_reference(db_path=MES_BOM_DB):
    """공유 DB를 읽기 전용으로 열어 품명과 리비전 제외 키를 읽는다."""
    db_path = Path(db_path)
    if not db_path.is_file():
        raise FileNotFoundError(f"품명 참조 DB를 찾을 수 없습니다: {db_path}")
    names, models = {}, {}
    uri = db_path.resolve().as_uri()
    if uri.startswith("file://") and not uri.startswith("file:///"):
        uri = "file:////" + uri[len("file://"):]
    with sqlite3.connect(uri + "?mode=ro", uri=True) as conn:
        for code, model, option in conn.execute(
            "SELECT part_code, model_code, option_code FROM mes_parts"
        ):
            if model:
                models[clean_part_no(code)] = clean_part_no(model) + clean_part_no(option)
        # 품목 마스터 품명을 우선 사용한다.
        for query in (
            "SELECT child_code, child_name FROM mes_bom ORDER BY id",
            "SELECT parent_code, parent_name FROM mes_routes ORDER BY parent_code",
            "SELECT part_code, part_name FROM mes_item_master ORDER BY part_code",
        ):
            for code, name in conn.execute(query):
                if name and str(name).strip():
                    names[clean_part_no(code)] = str(name).strip()
    return names, models


def revision_key(part, models):
    part = clean_part_no(part)
    if part in models:
        return models[part]
    match = re.fullmatch(r"([A-Z]{2}\d{6})[A-Z]*", part)
    return match.group(1) if match else part


def parse_bom_levels(values):
    """ERP의 들여쓰기/화살표가 붙은 레벨도 숫자로 변환한다."""
    def parse(value):
        if pd.isna(value):
            return None
        match = re.search(r"(\d+(?:\.0+)?)\s*$", str(value))
        return float(match.group(1)) if match else None
    return pd.to_numeric(values.map(parse), errors="coerce")


def mark_shared_materials(bom_df, names, models):
    """0레벨별 1~2레벨 사용처를 모아 다른 완성품번을 표시한다."""
    result = bom_df.copy()
    owners, row_owners, uses = {}, [], {}
    current = None
    levels = parse_bom_levels(result[BOM_LEVEL_COL])
    for part, level in zip(result[BOM_PART_COL], levels):
        code = clean_part_no(part)
        key = revision_key(code, models)
        if pd.notna(level) and level == 0:
            current = key if key else None
            if current:
                owners.setdefault(current, []).append(code)
        row_owners.append(current)
        if current and code and pd.notna(level) and 1 <= level <= 2:
            uses.setdefault(key, set()).add(current)

    values = []
    for part, level, owner in zip(result[BOM_PART_COL], levels, row_owners):
        others = (uses.get(revision_key(part, models), set()) - {owner}
                  if owner and pd.notna(level) and 1 <= level <= 2 else set())
        values.append(", ".join(dict.fromkeys(
            code for key in sorted(others) for code in owners[key]
        )))
    result[SHARED_COL] = values
    return result


# =========================
# 파일 선택
# =========================

def select_file(title, parent):
    return filedialog.askopenfilename(
        parent=parent,
        title=title,
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )


def clean_part_no(value):
    if pd.isna(value):
        return ""
    return str(value).strip().replace("-", "").upper()


def read_plan_file(plan_file):

    df = pd.read_excel(
        plan_file,
        sheet_name="완성공정(실적)",
        header=None,
        usecols=[PLAN_PART_COL_INDEX, PLAN_QTY_COL_INDEX],
        skiprows=35,
        engine="calamine"
    )

    df.columns = ["품번", "계획수량"]

    df["품번정리"] = df["품번"].apply(clean_part_no)

    df["계획수량"] = (
        pd.to_numeric(df["계획수량"], errors="coerce")
        .fillna(0)
    )

    plan_sum = (
        df[df["품번정리"] != ""]
        .groupby("품번정리", as_index=False)["계획수량"]
        .sum()
    )

    plan_sum = plan_sum[
        plan_sum["계획수량"] > 0
    ]

    planned_parts = set(plan_sum["품번정리"])

    return planned_parts, plan_sum


def filter_bom_with_children(bom_df, planned_parts):
    """
    BOM 구조에서 계획 품번이 나오면,
    해당 행부터 다음 동일/상위 레벨이 나오기 전까지 하위레벨을 모두 유지
    """

    keep_indexes = []

    levels = parse_bom_levels(bom_df[BOM_LEVEL_COL])
    parts = bom_df["품번정리"]

    i = 0
    while i < len(bom_df):
        part = parts.iloc[i]
        level = levels.iloc[i]

        if part in planned_parts and pd.notna(level):
            keep_indexes.append(i)

            j = i + 1
            while j < len(bom_df):
                next_level = levels.iloc[j]

                if pd.notna(next_level) and next_level <= level:
                    break

                keep_indexes.append(j)
                j += 1

            i = j
        else:
            i += 1

    return bom_df.iloc[sorted(set(keep_indexes))].copy()


def mark_bom_plan_hierarchy(bom_df, planned_parts):
    """
    전체 BOM은 유지하고, 계획 품번 행과 해당 하위 레벨 행만 색칠 대상으로 표시한다.
    """

    result_df = bom_df.copy()
    levels = parse_bom_levels(result_df[BOM_LEVEL_COL])
    parts = result_df["품번정리"]
    marks = []
    planned_level_stack = []

    for part, level in zip(parts, levels):
        if pd.notna(level):
            while planned_level_stack and level <= planned_level_stack[-1]:
                planned_level_stack.pop()

        if part in planned_parts and pd.notna(level):
            marks.append(HIGHLIGHT_PLAN)
            planned_level_stack.append(level)
        elif planned_level_stack:
            marks.append(HIGHLIGHT_CHILD)
        else:
            marks.append("")

    result_df[HIGHLIGHT_COL] = marks
    return result_df

def move_column_after(df, column_name, after_column):
    cols = list(df.columns)

    if column_name not in cols or after_column not in cols:
        return df

    cols.remove(column_name)
    idx = cols.index(after_column) + 1
    cols.insert(idx, column_name)

    return df[cols]

def format_result_excel(file_path, progress=None):
    wb = load_workbook(file_path)
    ws = wb.active

    if progress:
        progress(82, "결과 엑셀 서식 적용 준비 중...")

    # 색칠 표시 컬럼 찾기
    highlight_col = None
    for cell in ws[1]:
        if cell.value == HIGHLIGHT_COL:
            highlight_col = cell.column
            break

    # 기본 스타일
    max_row = max(ws.max_row, 1)
    for row in ws.iter_rows():
        if progress and row[0].row % 200 == 0:
            percent = 82 + int(row[0].row / max_row * 8)
            progress(percent, f"기본 서식 적용 중... {row[0].row}/{max_row}")

        for cell in row:
            cell.font = Font(name="맑은 고딕", size=10)
            cell.alignment = Alignment(
                vertical="center",
            )

    # 계획 품번은 연노랑, 하위 레벨은 연하늘로 색칠
    if highlight_col:
        plan_fill = PatternFill(fill_type="solid", fgColor="FFF2CC")   # 연노랑
        child_fill = PatternFill(fill_type="solid", fgColor="DDEBF7")  # 연하늘

        for row in range(2, ws.max_row + 1):
            if progress and row % 200 == 0:
                percent = 90 + int(row / max_row * 6)
                progress(percent, f"계획 품번 색상 적용 중... {row}/{max_row}")

            highlight_value = ws.cell(row=row, column=highlight_col).value

            if highlight_value == HIGHLIGHT_PLAN:
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = plan_fill
                    ws.cell(row=row, column=col).font = Font(
                        name="맑은 고딕",
                        size=10,
                        bold=True
                    )
            elif highlight_value == HIGHLIGHT_CHILD:
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = child_fill

        ws.delete_cols(highlight_col)

    if progress:
        progress(98, "결과 엑셀 저장 중...")

    wb.save(file_path)
    wb.close()


def main():
    root = Tk()
    root.withdraw()

    # 최상위로 올리기
    root.attributes("-topmost", True)
    root.lift()
    root.focus_force()

    bom_file = select_file("BOM 기준 재고 현황 파일 선택", root)
    if not bom_file:
        return

    adj_file = select_file("재고실사조정 파일 선택", root)
    if not adj_file:
        return

    plan_file = select_file("계획 수량 파일 선택", root)
    if not plan_file:
        return

    save_file = filedialog.asksaveasfilename(
        parent=root,
        title="결과 파일 저장",
        initialfile=f"BOM_결과_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")]
    )
    if not save_file:
        return

    progress_win, progress = create_progress_window(root, "BOM 결과 생성 진행")

    try:
        # =========================
        # BOM 기준 재고 현황
        # =========================

        progress(5, "BOM 기준 재고 현황 읽는 중...")
        bom_df = pd.read_excel(bom_file, engine="calamine")
        bom_df["품번정리"] = bom_df[BOM_PART_COL].apply(clean_part_no)
        progress(12, "공용 자재 및 완성품번 조회 중...")
        part_names, part_models = load_mes_part_reference()
        bom_df = mark_shared_materials(bom_df, part_names, part_models)

        # =========================
        # 재고실사조정 - 재공만 추출
        # =========================

        progress(20, "재고실사조정 파일 읽는 중...")
        adj_df = pd.read_excel(adj_file, engine="calamine")
        adj_df["품번정리"] = adj_df[ADJ_PART_COL].apply(clean_part_no)

        progress(32, "재공 수량 집계 중...")
        wip_df = adj_df[
            adj_df[ADJ_LOT_TYPE_COL].astype(str).str.strip() == "재공"
        ].copy()

        wip_sum = (
            wip_df
            .groupby("품번정리", as_index=False)[ADJ_QTY_COL]
            .sum()
            .rename(columns={ADJ_QTY_COL: "재공"})
        )

        bom_df = bom_df.merge(wip_sum, on="품번정리", how="left")
        bom_df["재공"] = bom_df["재공"].fillna(0)

        # =========================
        # 협력사 정보 삽입
        # =========================

        progress(45, "DB에서 대표 협력사 읽는 중...")
        suppliers = load_suppliers(MES_BOM_DB.with_name('erp_parts.db'))
        bom_df['협력사'] = bom_df['품번정리'].map(suppliers).fillna('')

        # =========================
        # 계획 품번 읽기
        # =========================

        progress(65, "계획 수량 파일 읽는 중...")
        planned_parts, plan_qty_df = read_plan_file(plan_file)

        # =========================
        # 전체 BOM 유지 + 계획 품번/하위레벨 색칠 대상 표시
        # =========================

        progress(72, "계획 수량 병합 중...")
        bom_df = bom_df.drop(columns=["계획수량"], errors="ignore")
        bom_df = bom_df.merge(plan_qty_df, on="품번정리", how="left")
        bom_df["계획수량"] = bom_df["계획수량"].fillna(0)

        progress(76, "계획 품번 하위 레벨 표시 중...")
        result_df = mark_bom_plan_hierarchy(bom_df, planned_parts)

        # 정리용 컬럼 제거
        result_df = result_df.drop(columns=["품번정리"], errors="ignore")

        result_df = move_column_after(result_df, "협력사", "품번")
        result_df = move_column_after(result_df, "계획수량", "소요량")
        result_df = move_column_after(result_df, "재공", "재고량")
        result_df = result_df[[c for c in result_df.columns if c != SHARED_COL] + [SHARED_COL]]

        progress(80, "결과 엑셀 파일 생성 중...")
        result_df.to_excel(save_file, index=False)

        format_result_excel(save_file, progress=progress)

        progress(100, "완료")
        progress_win.destroy()
        messagebox.showinfo("완료", f"결과 파일 생성 완료\n\n{save_file}")

    except Exception as e:
        progress_win.destroy()
        messagebox.showerror("오류", f"처리 중 오류가 발생했습니다.\n\n{e}")


if __name__ == "__main__":
    main()
