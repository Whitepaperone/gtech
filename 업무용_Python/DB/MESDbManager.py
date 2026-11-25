"""MES 경로/BOM DB 관리. 실행: python MESDbManager.py"""
from __future__ import annotations

# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[1]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))


import argparse
from contextlib import nullcontext
from collections import Counter
from datetime import datetime
import json
import re
from pathlib import Path
import sqlite3
import sys
import unicodedata
import uuid

LOCAL = Path(__file__).resolve().parent / '.local-python'
if LOCAL.is_dir():
    sys.path.insert(0, str(LOCAL))

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else _base / 'DB'
DEFAULT_DB = APP_DIR / 'mes_bom.db'
ROUTE_HEADERS = ['품목코드(코드)', '품목코드', '경로유형', '경로코드', '입고창고', '사용유무']
BOM_HEADERS = ['품목코드(코드)', '품목코드', '경로명', '공정순서', '공정코드',
               '자품목코드순번', '자품목코드(코드)', '자품목코드', '공용여부',
               '소진수량', '소진단위', '출고창고명', '메인자재여부', '과출고비율',
               '자품목유형', '손실률(%)']
ROUTE_COLUMNS = ['parent_code', 'parent_name', 'route_type', 'route_code',
                 'receipt_warehouse', 'use_status']
BOM_COLUMNS = ['parent_code', 'parent_name', 'route_name', 'process_order',
               'process_code', 'child_sequence', 'child_code', 'child_name',
               'shared_flag', 'consumption_qty', 'consumption_unit', 'issue_warehouse',
               'main_material_flag', 'over_issue_ratio', 'child_type', 'loss_rate']
ITEM_HEADERS = ['품목코드', '품명', '품목유형', '품목구분', '사용유무', '입고창고명', '출고창고명']


PRODUCTION_ROUTES = {'TUBEASSY&FLUX', 'INNERFIN', 'TUBEPLATE절단>TUBEPLATEFLUX'}


def text(value):
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


class ManagedConnection(sqlite3.Connection):
    def __exit__(self, *args):
        try:
            return super().__exit__(*args)
        finally:
            self.close()


def connect(path=DEFAULT_DB):
    conn = sqlite3.connect(path, factory=ManagedConnection)
    conn.execute('PRAGMA foreign_keys=ON')
    try:
        schema = Path(__file__).with_name('mes_schema.sql')
        if not schema.is_file():
            schema = APP_DIR / 'mes_schema.sql'
        schema_sql = schema.read_text(encoding='utf-8')
        conn.executescript(schema_sql)
        migrate_route_fk(conn, schema_sql)
        initialize_part_history(conn)
        return conn
    except Exception:
        conn.rollback()
        conn.close()
        raise


def route_candidates(routes, parent, name):
    # 경로유형은 경로 마스터에만 존재한다. 공정코드는 연결 키가 아니다.
    return [key for key in routes if key[0] == parent and key[2] == name]


def parse_part(part):
    match = re.fullmatch(r'((?:S-)?(?:[A-Z]-|[A-Z]{2})[0-9]{6})([A-Z])(?:-(.+))?', part)
    if not match:
        return None, None, None, None, '확인 필요'
    model, revision, option = match.groups()
    return model, revision, ord(revision) - ord('A') + 1, option or '', '정상'


def save_parts(conn, codes):
    now = datetime.now().astimezone().isoformat(timespec='seconds')
    conn.executemany('INSERT INTO mes_parts VALUES(?,?,?,?,?,?,?) ON CONFLICT(part_code) '
                     'DO UPDATE SET model_code=excluded.model_code,revision=excluded.revision,'
                     'revision_order=excluded.revision_order,option_code=excluded.option_code,'
                     'parse_status=excluded.parse_status,updated_at=excluded.updated_at',
                     [(code, *parse_part(code), now) for code in set(codes)])


def snapshot(conn, parents, reason, import_id=None):
    for parent in sorted(set(parents)):
        if not conn.execute('SELECT 1 FROM mes_parts WHERE part_code=?', (parent,)).fetchone():
            continue
        payload = []
        for table in ('mes_routes', 'mes_bom'):
            cursor = conn.execute(f'SELECT * FROM {table} WHERE parent_code=?', (parent,))
            names = [d[0] for d in cursor.description]
            payload.append(json.dumps([dict(zip(names, row)) for row in cursor], ensure_ascii=False))
        conn.execute('INSERT INTO mes_bom_versions(parent_code,recorded_at,reason,import_id,routes_json,bom_json) '
                     'VALUES(?,?,?,?,?,?)', (parent, datetime.now().astimezone().isoformat(timespec='microseconds'),
                                            reason, import_id, *payload))


def initialize_part_history(conn):
    codes = {r[0] for r in conn.execute('SELECT parent_code FROM mes_routes UNION '
                                       'SELECT parent_code FROM mes_bom UNION SELECT child_code FROM mes_bom')}
    existing = {r[0] for r in conn.execute('SELECT part_code FROM mes_parts')}
    save_parts(conn, codes - existing)
    parents = {r[0] for r in conn.execute('SELECT parent_code FROM mes_routes UNION SELECT parent_code FROM mes_bom')}
    recorded = {r[0] for r in conn.execute('SELECT DISTINCT parent_code FROM mes_bom_versions')}
    snapshot(conn, parents - recorded, '기존 DB 최초 보존')
    conn.commit()


def previous_bom_versions(conn, part):
    """같은 모델·옵션의 낮은 리비전과 그 BOM 이력을 가까운 순서로 반환한다."""
    model, _, order, option, status = parse_part(part)
    if status != '정상':
        raise ValueError('품번 형식을 확인하세요.')
    return conn.execute('SELECT p.part_code,p.revision,v.id,v.recorded_at,v.bom_json '
                        'FROM mes_parts p JOIN mes_bom_versions v ON v.parent_code=p.part_code '
                        'WHERE p.model_code=? AND p.option_code=? AND p.revision_order<? '
                        'ORDER BY p.revision_order DESC,v.id DESC', (model, option, order)).fetchall()


def migrate_route_fk(conn, schema_sql):
    """기존 DB도 연결이 확정되는 경우에만 원자적으로 FK 구조로 이전한다."""
    current_sql = conn.execute("SELECT sql FROM sqlite_master WHERE name='mes_bom'").fetchone()[0]
    if 'CHECK(route_code = route_name)' in current_sql:
        return
    conn.execute('BEGIN IMMEDIATE')
    keys = list(conn.execute('SELECT parent_code,route_type,route_code FROM mes_routes'))
    old_columns = [row[1] for row in conn.execute('PRAGMA table_info(mes_bom)')
                   if row[1] not in ('route_type', 'route_code')]
    old_rows = conn.execute('SELECT ' + ','.join(old_columns) + ' FROM mes_bom').fetchall()
    converted = []
    for row in old_rows:
        record = dict(zip(old_columns, row))
        candidates = route_candidates(keys, record['parent_code'], record['route_name'])
        if len(candidates) != 1:
            raise ValueError(f"기존 BOM #{record['id']}: 경로 연결이 {len(candidates)}개입니다. "
                             '기존 DB는 유지됩니다. 새 DB 파일을 선택하고 원본 자료를 다시 반영하세요.')
        converted.append(list(row) + list(candidates[0][1:]))
    start = schema_sql.index('CREATE TABLE IF NOT EXISTS mes_bom (')
    end = schema_sql.index('\n);', start) + 3
    conn.execute(schema_sql[start:end].replace('mes_bom (', 'mes_bom_new (', 1))
    fields = old_columns + ['route_type', 'route_code']
    conn.executemany(f'INSERT INTO mes_bom_new ({",".join(fields)}) '
                     f'VALUES ({",".join("?" for _ in fields)})', converted)
    conn.execute('DROP TABLE mes_bom')
    conn.execute('ALTER TABLE mes_bom_new RENAME TO mes_bom')
    conn.execute('CREATE INDEX idx_mes_bom_parent ON mes_bom(parent_code, route_name)')
    conn.execute('CREATE INDEX idx_mes_bom_child ON mes_bom(child_code)')
    conn.commit()


def header_key(value):
    value = unicodedata.normalize('NFKC', text(value))
    return ''.join(c for c in value if not c.isspace() and unicodedata.category(c) != 'Cf')


def read_rows(path, headers, include_extra=False, allow_blank_code=False):
    """첫 100행에서 공백·줄바꿈·전각 표기를 정규화해 헤더를 찾는다."""
    from openpyxl import load_workbook
    book = load_workbook(path, read_only=True, data_only=False)
    found = []
    diagnostics = []
    expected = [header_key(h) for h in headers]
    try:
        for ws in book:
            best = None
            # 잘못 저장된 시트 dimension이 실제 헤더 열을 잘라내는 경우도 지원.
            ws.reset_dimensions()
            for row in ws.iter_rows(max_row=100):
                names = [text(c.value) for c in row]
                keys = [header_key(n) for n in names]
                score = len(set(expected) & set(keys))
                if best is None or score > best[0]:
                    missing = [h for h, key in zip(headers, expected) if key not in keys]
                    best = (score, row[0].row if row else 1, missing, names, keys)
                if set(expected) <= set(keys):
                    if any(keys.count(h) != 1 for h in expected):
                        raise ValueError(f'{ws.title}: 필수 헤더 중복')
                    if include_extra and len([n for n in keys if n]) != len(set(n for n in keys if n)):
                        raise ValueError(f'{ws.title}: 원본 헤더 중복')
                    found.append((ws, row[0].row, [keys.index(h) for h in expected], names))
                    break
            if best:
                _, row_number, missing, names, keys = best
                detected = [kind for kind, required in [('품목', ITEM_HEADERS), ('경로', ROUTE_HEADERS), ('BOM', BOM_HEADERS)]
                            if {header_key(h) for h in required} <= set(keys)]
                diagnostics.append(f'{ws.title} {row_number}행: 누락 헤더: {", ".join(missing)}\n'
                                   f'실제 헤더: {", ".join(n for n in names if n)}' +
                                   (f'\n감지된 파일 종류: {", ".join(detected)}. 화면의 종류 선택을 확인하세요.' if detected else ''))
        if not found:
            kind = '품목' if headers == ITEM_HEADERS else '경로' if headers == ROUTE_HEADERS else 'BOM'
            raise ValueError(f'{Path(path).name}: 선택한 종류({kind})의 필수 헤더를 찾지 못했습니다.\n' + '\n\n'.join(diagnostics))
        if len(found) > 1:
            raise ValueError(f'{Path(path).name}: 해당 헤더 시트가 여러 개입니다: '
                             + ', '.join(ws.title for ws, *_ in found) + '. 대상 시트 하나를 별도 파일로 저장하세요.')
        ws, start, indices, source_headers = found[0]
        result = []
        for cells in ws.iter_rows(min_row=start + 1):
            def cell_value(i):
                return cells[i].value if i < len(cells) else None
            selected = ([cells[i] for i, name in enumerate(source_headers) if name and i < len(cells)]
                        if include_extra else [cells[i] for i in indices if i < len(cells)])
            values = [text(cell_value(i)) for i in indices]
            if not any(values):
                continue
            if any(c.data_type == 'f' for c in selected):
                raise ValueError(f'{ws.title} {cells[0].row}행: 수식을 값으로 붙여넣은 뒤 다시 선택하세요.')
            if any(c.data_type == 'e' for c in selected):
                raise ValueError(f'{ws.title} {cells[0].row}행: Excel 오류 셀이 있습니다.')
            if not values[0] and not allow_blank_code:
                raise ValueError(f'{ws.title} {cells[0].row}행: 모품번(품목코드(코드))이 없어 갱신 범위를 판단할 수 없습니다.')
            record = (values, ws.title, cells[0].row)
            if include_extra:
                record += ({h: text(cell_value(i)) for i, h in enumerate(source_headers) if h},)
            result.append(record)
        return result
    finally:
        book.close()


def item_status(conn, part):
    row = conn.execute('SELECT use_status FROM mes_item_master WHERE part_code=?', (part,)).fetchone()
    return row[0] if row else '등록 확인 필요'


def bom_exclusion_reason(conn, values, excluded):
    # 경로를 요구하기 전에 구성 대상인지 판단한다.
    if item_status(conn, values[0]) == '미사용' or item_status(conn, values[6]) == '미사용':
        return 'MES 품목 마스터: 모품목 또는 자품목 미사용'
    if values[6] and not values[7]:
        return '미사용 자품목: 자품번은 있으나 자품목코드 표시값 없음'
    missing = [BOM_HEADERS[i] for i in (1, 2, 4, 6, 7) if not values[i]]
    if missing:
        return '필수 정보 누락: ' + ', '.join(missing)
    if values[6] in excluded:
        return 'MES 제외 품번'
    return ''


def production_parent(parent, route):
    if header_key(route).upper() in PRODUCTION_ROUTES and not parent.startswith('S-'):
        return 'S-' + parent
    return parent


def resolve_production_parents(conn, routes, bom, initial=False):
    """원품목/경로 미사용을 먼저 제외한 뒤 필요한 생산품번만 조회한다."""
    explicit = [(v[0], v[2], header_key(v[3])) for v, _, _ in routes if v[0].startswith('S-')]
    preferred_routes = []
    ignored_routes = []
    for values, sheet, row in routes:
        parent, _, kind, code, _, _ = values
        target = production_parent(parent, code)
        superseded = target != parent and any(
            p == target and k == kind and (kind == '대표경로' or c == header_key(code))
            for p, k, c in explicit)
        if superseded:
            ignored_routes.append(('경로', sheet, row, parent,
                                   f'발주품번의 잔존 경로 제외: {target}의 명시적 경로 우선'))
        else:
            preferred_routes.append((values, sheet, row))
    routes = preferred_routes
    known_routes = {v[0] for v, _, _ in routes if v[0].startswith('S-')}
    known_routes.update(r[0] for r in conn.execute("SELECT DISTINCT parent_code FROM mes_routes WHERE parent_code LIKE 'S-%'"))
    known_items = {r[0] for r in conn.execute("SELECT part_code FROM mes_item_master WHERE part_code LIKE 'S-%'")}
    excluded = {r[0] for r in conn.execute('SELECT part_code FROM mes_excluded_parts')}
    bom_reasons = {}
    def inactive_route(parent, code):
        target = production_parent(parent, code)
        matches = [v for v, _, _ in routes
                   if v[0] in (parent, target) and header_key(v[3]) == header_key(code)]
        return any(v[5] == '미사용' for v in matches)
    def resolve(records, index):
        result = []
        for values, sheet, row in records:
            values = list(values)
            if index == 3:
                skip = (item_status(conn, values[0]) == '미사용' or values[5] == '미사용'
                        or not values[1] or not values[2] or not values[3])
            else:
                reason = bom_exclusion_reason(conn, values, excluded)
                if not reason and inactive_route(values[0], values[index]):
                    reason = '미사용 경로'
                if reason:
                    bom_reasons[(sheet, row)] = reason
                skip = bool(reason)
            if skip:
                result.append((values, sheet, row))
                continue
            target = production_parent(values[0], values[index])
            if target != values[0]:
                if target not in known_routes and target not in known_items:
                    if initial:
                        reason = f'생산품번 {target} 연결 확인 필요 (초기 원본 보관)'
                        if index == 3:
                            ignored_routes.append(('경로', sheet, row, values[0], reason))
                        else:
                            bom_reasons[(sheet, row)] = reason
                            result.append((values, sheet, row))
                        continue
                    raise ValueError(f'{sheet} {row}행: 경로 {values[index]}의 생산품번 {target}을 찾을 수 없습니다. '
                                     '해당 생산품번의 MES 품목정보 또는 경로정보를 먼저/함께 등록하세요.')
                values[0] = target
            result.append((values, sheet, row))
        return result
    return resolve(routes, 3), resolve(bom, 2), bom_reasons, ignored_routes


def update_items(db, item_file, preview=False, connection=None):
    rows = read_rows(item_file, ITEM_HEADERS, include_extra=True)
    if not rows:
        raise ValueError('품목정보 파일에 데이터가 없습니다.')
    seen = set()
    for values, sheet, row, _ in rows:
        if values[0] in seen:
            raise ValueError(f'{sheet} {row}행: 품목코드 중복 {values[0]}')
        seen.add(values[0])
        if values[4] not in ('사용', '미사용'):
            raise ValueError(f'{sheet} {row}행: 사용유무는 사용/미사용이어야 합니다.')
    with (nullcontext(connection) if connection is not None else connect(db)) as conn:
        if connection is None:
            conn.execute('BEGIN IMMEDIATE')
        inactive = {v[0] for v, _, _, _ in rows if v[4] == '미사용'}
        affected = set()
        removed = set()
        for code in inactive:
            affected.update(r[0] for r in conn.execute('SELECT DISTINCT parent_code FROM mes_bom WHERE parent_code=? OR child_code=?', (code, code)))
            affected.update(r[0] for r in conn.execute('SELECT parent_code FROM mes_routes WHERE parent_code=?', (code,)))
            removed.update(r[0] for r in conn.execute('SELECT id FROM mes_bom WHERE parent_code=? OR child_code=?', (code, code)))
        summary = {'items': len(rows), 'active': len(rows) - len(inactive), 'inactive': len(inactive),
                   'affected_parents': len(affected), 'bom_rows_to_remove': len(removed)}
        if preview:
            return summary
        now = datetime.now().astimezone().isoformat(timespec='seconds')
        run = conn.execute('INSERT INTO mes_item_imports(imported_at,source_file,summary_json) VALUES(?,?,?)',
                           (now, str(Path(item_file).resolve()), json.dumps(summary, ensure_ascii=False))).lastrowid
        save_parts(conn, seen)
        for values, sheet, row, raw in rows:
            conn.execute('INSERT INTO mes_item_master VALUES(?,?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(part_code) '
                         'DO UPDATE SET part_name=excluded.part_name,item_type=excluded.item_type,'
                         'item_category=excluded.item_category,use_status=excluded.use_status,'
                         'receipt_warehouse=excluded.receipt_warehouse,issue_warehouse=excluded.issue_warehouse,'
                         'raw_json=excluded.raw_json,import_id=excluded.import_id,source_sheet=excluded.source_sheet,'
                         'source_row=excluded.source_row,updated_at=excluded.updated_at',
                         (*values, json.dumps(raw, ensure_ascii=False), run, sheet, row, now))
        for code in inactive:
            conn.execute('DELETE FROM mes_bom WHERE parent_code=? OR child_code=?', (code, code))
            conn.execute('DELETE FROM mes_routes WHERE parent_code=?', (code,))
        snapshot(conn, affected, 'MES 품목정보 미사용 반영')
        return summary


def prepare(route_file, bom_file, conn, initial=False):
    routes = read_rows(route_file, ROUTE_HEADERS, allow_blank_code=initial) if route_file else []
    bom = read_rows(bom_file, BOM_HEADERS, allow_blank_code=initial) if bom_file else []
    initial_issues = []
    if initial:
        clean_routes = []
        rep_counts = Counter(v[0] for v, _, _ in routes if v[2] == '대표경로')
        key_counts = Counter((v[0], v[2], v[3]) for v, _, _ in routes)
        for v, sheet, row in routes:
            reason = ''
            if not v[0] or v[5] not in ('사용', '미사용'):
                reason = '품번/사용유무 확인 필요'
            elif (v[2] == '대표경로' and rep_counts[v[0]] > 1) or key_counts[(v[0], v[2], v[3])] > 1:
                reason = '중복 경로 확인 필요'
            if reason:
                initial_issues.append(('경로', sheet, row, v[0], reason + ' (초기 원본 보관)'))
            else:
                clean_routes.append((v, sheet, row))
        routes = clean_routes
    if route_file and not routes and not initial:
        raise ValueError('경로 파일에 데이터가 없습니다. 빈 파일로 DB를 지우지 않습니다.')
    routes, bom, early_bom_reasons, ignored_routes = resolve_production_parents(conn, routes, bom, initial)
    ignored_routes += initial_issues
    if not route_file:
        for parent in sorted({v[0] for v, _, _ in bom}):
            for row in conn.execute('SELECT ' + ','.join(ROUTE_COLUMNS) + ',source_sheet,source_row FROM mes_routes WHERE parent_code=?', (parent,)):
                routes.append((list(row[:6]), row[6], row[7]))
    if not bom_file:
        for parent in sorted({v[0] for v, _, _ in routes}):
            for row in conn.execute('SELECT ' + ','.join(BOM_COLUMNS) + ',source_sheet,source_row FROM mes_bom WHERE parent_code=?', (parent,)):
                bom.append((list(row[:16]), row[16], row[17]))
    counts = Counter(route_input=len(routes) + len(ignored_routes), bom_input=len(bom),
                     route_filtered=len(ignored_routes))
    issues = list(ignored_routes)
    active, route_keys = [], {}
    representative_parents = set()
    inactive_keys = set()
    active_parents = set()
    for values, sheet, row in routes:
        parent, name, kind, code, _, status = values
        if kind == '대표경로':
            if parent in representative_parents:
                raise ValueError(f'{sheet} {row}행: {parent} 대표경로가 중복되었습니다. '
                                 '어느 행이 최신인지 판단할 수 없어 반영을 중단합니다. 대표경로를 하나만 남겨주세요.')
            representative_parents.add(parent)
        if status not in ('사용', '미사용'):
            raise ValueError(f'{sheet} {row}행: 사용유무는 사용/미사용이어야 합니다: {status!r}')
        key = (parent, kind, code)
        if key in route_keys:
            raise ValueError(f'{sheet} {row}행: 경로 키 중복 {key}')
        route_keys[key] = values
        reason = ''
        if item_status(conn, parent) == '미사용':
            reason = 'MES 품목 마스터: 모품목 미사용'
        elif not name:
            reason = '품목정보 없음'
        elif status == '미사용':
            reason = '미사용 경로'
        elif not kind or not code:
            reason = '경로유형/경로코드 누락'
        if reason:
            inactive_keys.add(key)
            issues.append(('경로', sheet, row, parent, reason))
            counts['route_filtered'] += 1
        else:
            active.append((values, sheet, row))
            active_parents.add(parent)
    route_parents = {v[0] for v, _, _ in routes}
    excluded = {r[0] for r in conn.execute('SELECT part_code FROM mes_excluded_parts')}
    extra = {v[0] for v, sheet, row in bom
             if (sheet, row) not in early_bom_reasons and not bom_exclusion_reason(conn, v, excluded)} - route_parents
    if extra and not initial:
        raise ValueError('BOM 모품번의 경로 정보가 파일 또는 DB에 없습니다. 경로정보를 먼저 등록하거나 함께 선택하세요: ' + ', '.join(sorted(extra)[:15]))
    kept = []
    active_keys = [(v[0], v[2], v[3]) for v, _, _ in active]
    for values, sheet, row in bom:
        parent = values[0]
        reason = early_bom_reasons.get((sheet, row), '') or bom_exclusion_reason(conn, values, excluded)
        if not reason and not parent:
            reason = '모품번 확인 필요 (초기 원본 보관)'
        if not reason and parent not in active_parents:
            reason = '사용 가능한 모품목 경로 없음'
        elif not reason and any(key[0] == parent and key[2] == values[2] for key in inactive_keys):
            reason = '미사용/불완전 경로'
        candidates = route_candidates(active_keys, parent, values[2])
        if not reason and len(candidates) != 1:
            reason = '연결할 사용 경로 없음' if not candidates else '경로 연결 중복: 경로유형/코드 확인 필요'
        if reason:
            issues.append(('BOM', sheet, row, parent, reason))
            counts['bom_filtered'] += 1
        else:
            kept.append((values + list(candidates[0][1:]), sheet, row))
    counts['route_saved'] = len(active)
    counts['bom_saved'] = len(kept)
    parents = route_parents if route_file else {v[0] for v, _, _ in bom}
    counts['parents_updated'] = len(parents)
    return active, kept, parents, dict(counts), issues


def update_db(db, route_file=None, bom_file=None, mode='partial', preview=False, connection=None, initial=False):
    if not route_file and not bom_file:
        raise ValueError('경로 또는 BOM 파일을 선택하세요.')
    if mode == 'full' and not (route_file and bom_file):
        raise ValueError('전체 교체는 경로와 BOM 파일을 함께 선택해야 합니다. 단독 갱신은 부분 교체를 사용하세요.')
    if mode not in ('partial', 'full'):
        raise ValueError('잘못된 갱신 모드')
    owns_connection = connection is None
    conn = connect(db) if owns_connection else connection
    try:
        # 준비와 쓰기를 동일 트랜잭션에서 수행한다. 검증 실패 시 기존 데이터 유지.
        if owns_connection:
            conn.execute('BEGIN IMMEDIATE')
        routes, bom, parents, summary, issues = prepare(route_file, bom_file, conn, initial)
        if preview:
            if owns_connection:
                conn.rollback()
            return summary, issues
        now = datetime.now().astimezone().isoformat(timespec='seconds')
        cursor = conn.execute('INSERT INTO import_runs(imported_at,route_file,bom_file,mode,summary_json) '
                              'VALUES(?,?,?,?,?)', (now, str(Path(route_file).resolve()) if route_file else '(DB 기존 경로)',
                              str(Path(bom_file).resolve()) if bom_file else '(DB 기존 BOM)', mode, json.dumps(summary, ensure_ascii=False)))
        run_id = cursor.lastrowid
        affected = set(parents)
        if mode == 'full':
            affected.update(r[0] for r in conn.execute('SELECT parent_code FROM mes_routes UNION SELECT parent_code FROM mes_bom'))
        save_parts(conn, [v[0] for v, _, _ in routes] +
                         [v[i] for v, _, _ in bom for i in (0, 6)])
        if mode == 'full':
            conn.execute('DELETE FROM mes_bom')
            conn.execute('DELETE FROM mes_routes')
        else:
            for parent in parents:
                conn.execute('DELETE FROM mes_bom WHERE parent_code=?', (parent,))
                if route_file:
                    conn.execute('DELETE FROM mes_routes WHERE parent_code=?', (parent,))
        for table, columns, records in [('mes_routes', ROUTE_COLUMNS, routes),
                                         ('mes_bom', BOM_COLUMNS + ['route_type', 'route_code'], bom)]:
            if table == 'mes_routes' and not route_file:
                continue
            fields = columns + ['import_id', 'source_sheet', 'source_row']
            sql = f'INSERT INTO {table} ({",".join(fields)}) VALUES ({",".join("?" for _ in fields)})'
            conn.executemany(sql, [values + [run_id, sheet, row] for values, sheet, row in records])
        snapshot(conn, affected, '엑셀 갱신', run_id)
        if owns_connection:
            conn.commit()
        return summary, issues
    except Exception:
        if owns_connection:
            conn.rollback()
        raise
    finally:
        if owns_connection:
            conn.close()


def update_files(db, files, preview=False, mode='partial', initial=False):
    """선택한 1~3종을 품목→경로/BOM 순으로 한 트랜잭션에 반영한다."""
    if not files or len(files) > 3 or any(k not in ('품목', '경로', 'BOM') for k in files):
        raise ValueError('품목·경로·BOM 중 필요한 파일을 최대 3개 선택하세요.')
    if initial and mode == 'full':
        raise ValueError('초기 등록에서는 전체 교체를 사용할 수 없습니다.')
    conn = connect(db)
    try:
        conn.execute('BEGIN IMMEDIATE')
        result = {}
        if initial:
            batch = uuid.uuid4().hex
            now = datetime.now().astimezone().isoformat(timespec='seconds')
            archived = 0
            for kind, path in files.items():
                headers = {'품목': ITEM_HEADERS, '경로': ROUTE_HEADERS, 'BOM': BOM_HEADERS}[kind]
                records = read_rows(path, headers, include_extra=True, allow_blank_code=True)
                conn.executemany('INSERT INTO mes_initial_rows(batch_id,kind,source_file,source_sheet,source_row,raw_json,registered_at) VALUES(?,?,?,?,?,?,?)',
                                 [(batch, kind, str(Path(path).resolve()), sheet, row,
                                   json.dumps(raw, ensure_ascii=False), now) for _, sheet, row, raw in records])
                archived += len(records)
            result['초기 원본 전체 등록'] = {'건수': archived, '배치': batch}
        if '품목' in files:
            if initial:
                conn.execute('SAVEPOINT initial_items')
            try:
                result['품목'] = update_items(db, files['품목'], connection=conn)
            except ValueError as exc:
                if not initial:
                    raise
                conn.execute('ROLLBACK TO initial_items')
                result['품목 검토사항'] = str(exc) + ' (품목 원본 전체 등록 완료, 현재 마스터 반영 보류)'
            finally:
                if initial:
                    conn.execute('RELEASE initial_items')
        if '경로' in files or 'BOM' in files:
            summary, issues = update_db(db, files.get('경로'), files.get('BOM'), mode, connection=conn, initial=initial)
            result['경로/BOM'] = {'집계': summary, '제외내역': issues}
        if preview:
            conn.rollback()
        else:
            conn.commit()
        return result
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def set_exclusion(db, part, reason='', remove=False):
    part = text(part)
    if not part:
        raise ValueError('제외 품번을 입력하세요.')
    with connect(db) as conn:
        if remove:
            conn.execute('DELETE FROM mes_excluded_parts WHERE part_code=?', (part,))
        else:
            conn.execute('INSERT INTO mes_excluded_parts VALUES(?,?,?) ON CONFLICT(part_code) '
                         'DO UPDATE SET reason=excluded.reason,updated_at=excluded.updated_at',
                         (part, reason, datetime.now().astimezone().isoformat(timespec='seconds')))
            parents = [r[0] for r in conn.execute('SELECT DISTINCT parent_code FROM mes_bom WHERE child_code=?', (part,))]
            conn.execute('DELETE FROM mes_bom WHERE child_code=?', (part,))
            snapshot(conn, parents, 'MES 제외 품번 등록: ' + part)


def run_gui(db):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    root = tk.Tk()
    root.title('기준정보 DB 관리 · ERP / MES / 협력사')
    root.geometry('1100x950')
    db_var = tk.StringVar(value=str(db))
    full = tk.BooleanVar(value=False)
    initial_mode = tk.BooleanVar(value=False)
    panel = ttk.Frame(root, padding=15)
    panel.pack(fill='both', expand=True)
    panel.columnconfigure(1, weight=1)
    def choose(var, database=False):
        path = (filedialog.asksaveasfilename(defaultextension='.db', filetypes=[('SQLite DB', '*.db')])
                if database else filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx *.xlsm')]))
        if path:
            var.set(path)
    ttk.Label(panel, text='DB 파일').grid(row=0, column=0, sticky='w')
    ttk.Entry(panel, textvariable=db_var).grid(row=0, column=1, sticky='ew', padx=8)
    ttk.Button(panel, text='선택', command=lambda: choose(db_var, True)).grid(row=0, column=2)
    slots_box = ttk.Frame(panel)
    slots_box.grid(row=1, column=0, columnspan=3, sticky='ew', pady=8)
    slots_box.columnconfigure(0, weight=1)
    slots = []
    for i in range(3):
        path, kind = tk.StringVar(), tk.StringVar(value=('품목', '경로', 'BOM')[i])
        slots.append((path, kind))
        ttk.Entry(slots_box, textvariable=path).grid(row=i, column=0, sticky='ew', pady=3)
        ttk.Button(slots_box, text='파일 선택', command=lambda v=path: choose(v)).grid(row=i, column=1, padx=4)
        ttk.Combobox(slots_box, textvariable=kind, values=('품목', '경로', 'BOM'), state='readonly', width=8).grid(row=i, column=2)
        ttk.Button(slots_box, text='비우기', command=lambda v=path: v.set('')).grid(row=i, column=3, padx=4)
    ttk.Label(panel, text='필요한 파일 1~3개와 종류를 선택하세요. 종류별 한 파일. BOM 단독 반영은 DB의 경로를 사용합니다.').grid(row=3, column=0, columnspan=3, sticky='w', pady=5)
    ttk.Checkbutton(panel, text='초기 등록: 원본 전체 보관, 연결 불가·중복은 검토사항으로 남기고 계속 진행',
                    variable=initial_mode).grid(row=2, column=0, columnspan=3, sticky='w')
    ttk.Checkbutton(panel, text='전체 교체 (파일에 없는 기존 품번도 삭제)', variable=full).grid(row=4, column=0, columnspan=3, sticky='w')
    output = tk.Text(panel, height=17, wrap='none')
    output.grid(row=6, column=0, columnspan=3, sticky='nsew', pady=10)
    panel.rowconfigure(6, weight=1)
    def show(value):
        output.delete('1.0', 'end')
        output.insert('end', value)
    def execute(preview):
        try:
            files = {}
            for path, kind in slots:
                if not path.get():
                    continue
                if kind.get() in files:
                    raise ValueError(f'{kind.get()} 파일은 한 번만 지정하세요.')
                files[kind.get()] = path.get()
            if not preview and full.get() and not messagebox.askyesno('전체 교체', '현재 경로/BOM 전체를 선택한 파일로 교체합니다. 진행할까요?'):
                return
            if initial_mode.get() and full.get():
                raise ValueError('초기 등록에서는 전체 교체 체크를 해제하세요.')
            backup = None
            if not preview:
                from SupplierDb import backup_database
                update_files(db_var.get(), files, True, 'full' if full.get() else 'partial', initial_mode.get())
                backup = backup_database(db_var.get())
            result = update_files(db_var.get(), files, preview, 'full' if full.get() else 'partial', initial_mode.get())
            if backup:
                result['backup'] = backup
            show(('검사 완료 (반영 안 함)' if preview else '선택 파일 DB 업데이트 완료') + '\n' +
                 json.dumps(result, ensure_ascii=False, indent=2))
        except Exception as exc:
            messagebox.showerror('처리 실패', str(exc))
    buttons = ttk.Frame(panel)
    buttons.grid(row=5, column=0, columnspan=3, sticky='w', pady=8)
    ttk.Button(buttons, text='파일 검사 / 제외 내역', command=lambda: execute(True)).pack(side='left', padx=3)
    ttk.Button(buttons, text='DB 업데이트', command=lambda: execute(False)).pack(side='left', padx=3)
    def inspect():
        try:
            with connect(db_var.get()) as conn:
                lines = [f'{table}: {conn.execute("SELECT COUNT(*) FROM " + table).fetchone()[0]:,}건'
                         for table in ('mes_initial_rows', 'mes_routes', 'mes_bom', 'mes_item_master', 'mes_parts', 'mes_bom_versions', 'mes_excluded_parts', 'import_runs')]
                lines += ['\n제외 품번'] + [f'{p}: {r}' for p, r in conn.execute('SELECT part_code,reason FROM mes_excluded_parts ORDER BY part_code')]
            show('\n'.join(lines))
        except Exception as exc:
            messagebox.showerror('조회 실패', str(exc))
    ttk.Button(buttons, text='DB 현황 / 제외 목록', command=inspect).pack(side='left', padx=3)
    def initial_rows():
        try:
            with connect(db_var.get()) as conn:
                last = conn.execute('SELECT batch_id FROM mes_initial_rows ORDER BY id DESC LIMIT 1').fetchone()
                if not last:
                    show('초기 등록 원본이 없습니다.')
                    return
                rows = conn.execute('SELECT kind,source_sheet,source_row,raw_json FROM mes_initial_rows WHERE batch_id=? ORDER BY id', last)
                show('\n'.join(f'{kind} / {sheet} {row}행\n{payload}' for kind, sheet, row, payload in rows))
        except Exception as exc:
            messagebox.showerror('초기 원본 조회 실패', str(exc))
    ttk.Button(buttons, text='최근 초기 등록 원본', command=initial_rows).pack(side='left', padx=3)
    part, reason = tk.StringVar(), tk.StringVar()
    exclusions = ttk.LabelFrame(panel, text='MES 제외 품번 관리 (부재료·부자재)', padding=8)
    exclusions.grid(row=7, column=0, columnspan=3, sticky='ew')
    ttk.Label(exclusions, text='품번').pack(side='left')
    ttk.Entry(exclusions, textvariable=part, width=20).pack(side='left', padx=5)
    ttk.Label(exclusions, text='사유').pack(side='left')
    ttk.Entry(exclusions, textvariable=reason, width=28).pack(side='left', padx=5)
    def exclude(remove=False):
        try:
            set_exclusion(db_var.get(), part.get(), reason.get(), remove)
            inspect()
        except Exception as exc:
            messagebox.showerror('처리 실패', str(exc))
    ttk.Button(exclusions, text='등록 / 변경', command=exclude).pack(side='left', padx=3)
    ttk.Button(exclusions, text='제외 해제', command=lambda: exclude(True)).pack(side='left', padx=3)
    ttk.Label(panel, text='제외 등록 시 해당 자품번의 기존 BOM도 제거합니다. 제외 해제 후에는 원본 파일을 다시 반영하세요.').grid(row=8, column=0, columnspan=3, sticky='w', pady=8)
    history_box = ttk.Frame(panel)
    history_box.grid(row=9, column=0, columnspan=3, sticky='ew')
    history_part = tk.StringVar()
    ttk.Label(history_box, text='이력 조회 품번').pack(side='left')
    ttk.Entry(history_box, textvariable=history_part, width=28).pack(side='left', padx=5)
    def history(previous=False):
        try:
            code = text(history_part.get())
            if not code:
                raise ValueError('이력 조회 품번을 입력하세요.')
            with connect(db_var.get()) as conn:
                if previous:
                    rows = previous_bom_versions(conn, code)
                else:
                    rows = conn.execute('SELECT p.part_code,p.revision,v.id,v.recorded_at,v.bom_json '
                                        'FROM mes_bom_versions v JOIN mes_parts p ON p.part_code=v.parent_code '
                                        'WHERE v.parent_code=? ORDER BY v.id DESC', (code,)).fetchall()
                lines = []
                for part_code, revision, version, recorded, payload in rows:
                    bom_rows = json.loads(payload)
                    lines.append(f'{part_code} / 리비전 {revision or "확인 필요"} / 버전 #{version} / {recorded} / BOM {len(bom_rows)}건')
                    lines.extend(f'  {r["route_name"]} / {r["process_code"]} / {r["child_code"]} / {r["consumption_qty"]} {r["consumption_unit"]}' for r in bom_rows)
                show('\n'.join(lines) or '일치하는 BOM 이력이 없습니다.')
        except Exception as exc:
            messagebox.showerror('조회 실패', str(exc))
    ttk.Button(history_box, text='해당 품번 이력', command=history).pack(side='left', padx=3)
    ttk.Button(history_box, text='동일 모델·옵션 이전 리비전', command=lambda: history(True)).pack(side='left', padx=3)
    def show_item():
        try:
            with connect(db_var.get()) as conn:
                cursor = conn.execute('SELECT part_code,part_name,item_type,item_category,use_status,receipt_warehouse,issue_warehouse,updated_at '
                                      'FROM mes_item_master WHERE part_code=?', (text(history_part.get()),))
                row = cursor.fetchone()
                show('\n'.join(f'{name}: {value}' for name, value in zip(ITEM_HEADERS + ['마지막 갱신'], row)) if row else '등록 확인 필요: 품목 마스터에 없습니다.')
        except Exception as exc:
            messagebox.showerror('품목 조회 실패', str(exc))
    ttk.Button(history_box, text='조회 품번의 품목정보', command=show_item).pack(side='left', padx=3)
    def open_bom_editor():
        try:
            from MESBomEditor import Editor
            editor = Editor(tk.Toplevel(root))
            editor.db_path.set(db_var.get())
        except Exception as exc:
            messagebox.showerror('MES BOM 편집기 실행 실패', str(exc))
    ttk.Button(panel, text='취탈리스트 / PDM → MES BOM 편집기 열기', command=open_bom_editor).grid(row=11, column=0, columnspan=3, sticky='ew', pady=5)
    erp_box = ttk.LabelFrame(panel, text='ERP 품목 / 대표 협력사 기준정보', padding=8)
    erp_box.grid(row=12, column=0, columnspan=3, sticky='ew', pady=5)
    erp_box.columnconfigure(1, weight=1)
    erp_db = tk.StringVar(value=str(Path(db).with_name('erp_parts.db')))
    erp_file, supplier_file = tk.StringVar(), tk.StringVar()
    ttk.Label(erp_box, text='ERP DB').grid(row=0, column=0, sticky='w')
    ttk.Entry(erp_box, textvariable=erp_db).grid(row=0, column=1, sticky='ew', padx=5)
    ttk.Button(erp_box, text='DB 선택', command=lambda: choose(erp_db, True)).grid(row=0, column=2)
    def update_reference(kind, preview=False):
        try:
            from SupplierDb import update_suppliers, backup_database
            if kind == 'supplier':
                if not supplier_file.get():
                    raise ValueError('협력사 기준정보 엑셀을 선택하세요.')
                result = update_suppliers(supplier_file.get(), erp_db.get(), preview)
            else:
                if not erp_file.get():
                    raise ValueError('ERP 품목상품 엑셀을 선택하세요.')
                from ERPPartsDb import add_erp_parts_from_excel
                backup = backup_database(erp_db.get())
                count = add_erp_parts_from_excel(erp_file.get(), erp_db.get())
                result = dict(count=count, backup=backup, source_file=erp_file.get())
            show(('검사 완료 (반영 안 함)' if preview else '기준정보 업데이트 완료') + '\n' + json.dumps(result, ensure_ascii=False, indent=2))
        except Exception as exc:
            messagebox.showerror('기준정보 처리 실패', str(exc))
    for row, label, variable, kind in [(1, 'ERP 품목상품', erp_file, 'erp'), (2, '협력사 기준정보', supplier_file, 'supplier')]:
        ttk.Label(erp_box, text=label).grid(row=row, column=0, sticky='w')
        ttk.Entry(erp_box, textvariable=variable).grid(row=row, column=1, sticky='ew', padx=5, pady=3)
        ttk.Button(erp_box, text='파일 선택', command=lambda v=variable: choose(v)).grid(row=row, column=2)
        ttk.Button(erp_box, text='업데이트', command=lambda k=kind: update_reference(k)).grid(row=row, column=3, padx=5)
    ttk.Button(erp_box, text='협력사 파일 검사', command=lambda: update_reference('supplier', True)).grid(row=3, column=0)
    def reference_status():
        try:
            from SupplierDb import readonly, supplier_status
            from contextlib import closing
            lines = [f'ERP DB: {erp_db.get()}']
            with closing(readonly(erp_db.get())) as conn:
                if conn.execute("SELECT 1 FROM sqlite_master WHERE name='erp_parts'").fetchone():
                    count, updated = conn.execute('SELECT COUNT(*),MAX(updated_at) FROM erp_parts').fetchone()
                    lines.append(f'ERP 품목: {count:,}건 / 마지막 갱신: {updated}')
                    lines.extend(f'원본: {r[0]}' for r in conn.execute('SELECT DISTINCT source_file FROM erp_parts ORDER BY updated_at DESC LIMIT 5'))
                has_suppliers = conn.execute("SELECT 1 FROM sqlite_master WHERE name='supplier_imports'").fetchone()
            lines.append(json.dumps(supplier_status(erp_db.get()), ensure_ascii=False, indent=2) if has_suppliers else '협력사: 미등록')
            show('\n'.join(lines))
        except Exception as exc:
            messagebox.showerror('기준정보 조회 실패', str(exc))
    ttk.Button(erp_box, text='ERP / 협력사 DB 현황', command=reference_status).grid(row=3, column=1, sticky='w')
    ttk.Label(erp_box, text='ERP: 기존 품목 유지·선택 품번 갱신 / 협력사: 전체 교체·동일 품번 첫 거래처 사용 / 업데이트 전 자동 백업').grid(row=4, column=0, columnspan=4, sticky='w', pady=4)
    root.mainloop()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--db', default=str(DEFAULT_DB))
    parser.add_argument('--routes', help='경로유형정보 xlsx')
    parser.add_argument('--bom', help='BOM정보 xlsx (같은 파일의 서로 다른 시트도 가능)')
    parser.add_argument('--items', help='MES 다운로드 품목정보 xlsx (별도 갱신)')
    parser.add_argument('--full', action='store_true')
    parser.add_argument('--preview', action='store_true')
    parser.add_argument('--init', action='store_true', help='빈 DB 생성')
    parser.add_argument('--initial-import', action='store_true', help='초기 자료 원본 전체 보관 및 가능한 구성 반영')
    args = parser.parse_args()
    if args.init:
        connect(args.db).close()
        print(f'DB 생성: {args.db}')
    elif args.items or args.routes or args.bom:
        files = {k: v for k, v in [('품목', args.items), ('경로', args.routes), ('BOM', args.bom)] if v}
        if args.initial_import and args.full:
            parser.error('초기 등록에서는 --full을 사용하지 마세요.')
        result = update_files(args.db, files, args.preview, 'full' if args.full else 'partial', args.initial_import)
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        run_gui(args.db)


if __name__ == '__main__':
    main()
