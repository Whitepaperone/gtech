"""ERP DB 안의 대표 협력사 기준정보 및 백업 관리."""
from contextlib import closing
from datetime import datetime
from pathlib import Path
import sqlite3
import sys

APP_DIR = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent
DEFAULT_ERP_DB = APP_DIR / 'erp_parts.db'


def part_key(value):
    return str(value or '').strip().replace('-', '').upper()


def readonly(path):
    uri = Path(path).resolve().as_uri()
    if uri.startswith('file://') and not uri.startswith('file:///'):
        uri = 'file:////' + uri[len('file://'):]
    return sqlite3.connect(uri + '?mode=ro', uri=True)


def backup_database(path):
    path = Path(path)
    if not path.is_file():
        return None
    folder = path.parent / 'db_backups'
    folder.mkdir(exist_ok=True)
    target = folder / f'{path.stem}_{datetime.now():%Y%m%d_%H%M%S_%f}.db'
    with closing(readonly(path)) as source, closing(sqlite3.connect(target)) as dest:
        source.backup(dest)
    return str(target)


def prepare_suppliers(records):
    """동일 품번은 엑셀의 첫 거래처만 선택. 빈 거래처는 오류로 처리."""
    selected = {}
    duplicates = 0
    for values, sheet, row in records:
        code, name = values
        key = part_key(code)
        if not key or not name.strip():
            raise ValueError(f'{sheet} {row}행: 품번과 거래처명이 필요합니다.')
        if key in selected:
            duplicates += 1
            continue
        selected[key] = (code, name.strip())
    if not selected:
        raise ValueError('등록할 협력사 정보가 없습니다.')
    return selected, duplicates


def read_supplier_rows(excel_path):
    """협력사 전용 양식: A열 품번, C열 거래처명."""
    from openpyxl import load_workbook
    import re
    book = load_workbook(excel_path, read_only=True, data_only=False)
    records, skipped = [], []
    matched = 0
    try:
        for sheet in book:
            sheet.reset_dimensions()
            header_found = False
            for row_number, cells in enumerate(sheet.iter_rows(max_col=3), start=1):
                values = [str(c.value).strip() if c.value is not None else '' for c in cells]
                code, name = values[0], values[2]
                if not header_found:
                    key = re.sub(r'\s+', '', code)
                    if key in ('품번', '품번(코드)', '품번(코드)[=품번]') and re.sub(r'\s+', '', name) == '거래처명':
                        header_found = True
                        matched += 1
                    elif row_number >= 100:
                        break
                    continue
                if not code and not name:
                    continue
                if any(c.data_type in ('f', 'e') for c in (cells[0], cells[2])):
                    raise ValueError(f'{sheet.title} {row_number}행: A열·C열의 수식/오류를 값으로 변환하세요.')
                if not code or not name:
                    skipped.append(f'{sheet.title} {row_number}행: ' + ('A열 품번 없음' if not code else 'C열 거래처명 없음'))
                    continue
                records.append(([code, name], sheet.title, row_number))
        if matched != 1:
            raise ValueError('협력사 파일은 A열에 품번(코드)[=품번] 또는 품번(코드)/품번, C열에 거래처명 헤더가 있는 시트 하나가 필요합니다.')
        return records, skipped
    finally:
        book.close()


def update_suppliers(excel_path, db_path=DEFAULT_ERP_DB, preview=False):
    records, skipped = read_supplier_rows(excel_path)
    selected, duplicates = prepare_suppliers(records)
    result = dict(count=len(selected), duplicate_rows=duplicates, source_file=str(excel_path),
                  skipped_rows=len(skipped), skipped_details=skipped)
    if preview:
        return result
    result['backup'] = backup_database(db_path)
    now = datetime.now().isoformat(timespec='seconds')
    with closing(sqlite3.connect(db_path)) as conn, conn:
        conn.execute('CREATE TABLE IF NOT EXISTS erp_suppliers ('
                     'part_key TEXT PRIMARY KEY,part_number TEXT NOT NULL,'
                     'supplier TEXT NOT NULL,source_file TEXT NOT NULL,updated_at TEXT NOT NULL)')
        conn.execute('CREATE TABLE IF NOT EXISTS supplier_imports ('
                     'id INTEGER PRIMARY KEY,source_file TEXT NOT NULL,updated_at TEXT NOT NULL,'
                     'part_count INTEGER NOT NULL,duplicate_rows INTEGER NOT NULL)')
        conn.execute('DELETE FROM erp_suppliers')
        conn.executemany('INSERT INTO erp_suppliers VALUES(?,?,?,?,?)',
                         [(k, c, s, str(excel_path), now) for k, (c, s) in selected.items()])
        conn.execute('INSERT INTO supplier_imports(source_file,updated_at,part_count,duplicate_rows) VALUES(?,?,?,?)',
                     (str(excel_path), now, len(selected), duplicates))
    return result


def load_suppliers(db_path=DEFAULT_ERP_DB):
    if not Path(db_path).is_file():
        raise FileNotFoundError(f'ERP DB가 없습니다: {db_path}')
    with closing(readonly(db_path)) as conn:
        if not conn.execute("SELECT 1 FROM sqlite_master WHERE name='erp_suppliers'").fetchone():
            raise ValueError('MESDbManager에서 협력사 기준정보를 먼저 업데이트하세요.')
        result = dict(conn.execute('SELECT part_key,supplier FROM erp_suppliers'))
    if not result:
        raise ValueError('협력사 기준정보가 비어 있습니다. MESDbManager에서 업데이트하세요.')
    return result


def supplier_status(db_path=DEFAULT_ERP_DB):
    with closing(readonly(db_path)) as conn:
        count = conn.execute('SELECT COUNT(*) FROM erp_suppliers').fetchone()[0]
        last = conn.execute('SELECT source_file,updated_at,part_count,duplicate_rows '
                            'FROM supplier_imports ORDER BY id DESC LIMIT 1').fetchone()
    return dict(count=count, last_import=last)
