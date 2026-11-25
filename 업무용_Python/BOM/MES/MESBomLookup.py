"""Read-only views of stored MES BOM rows, without editor transformations."""

# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

from collections import defaultdict
from contextlib import closing
import json
from pathlib import Path
import sqlite3
from SqlitePaths import readonly_uri


def read_lookup_db(path, include_saved=True):
    from MESBomModel import read_db
    db = read_db(path)
    if not include_saved:
        return db
    with closing(sqlite3.connect(readonly_uri(Path(path).resolve()), uri=True)) as conn:
        if not conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='mes_bom_draft_backups'").fetchone():
            return db
        columns = {r[1] for r in conn.execute('PRAGMA table_info(mes_bom_draft_backups)')}
        extras = ','.join(name if name in columns else "'[]'" for name in ('routes_json', 'items_json'))
        backups = conn.execute(f"SELECT project_json,bom_json,{extras} FROM mes_bom_draft_backups WHERE status=? ORDER BY id",
                               ('저장 완료',)).fetchall()
    for project_json, bom_json, routes_json, items_json in backups:
        project = json.loads(project_json)
        accessories = {n['part'] for n in project['nodes'] if n['stage'] in ('ACCESSORY SET', '출하-액세사리')}
        db.setdefault('accessory_parts', set()).update(accessories)
        # Reused subassemblies retain their confirmed/previously saved children.
        parents = {n['part'] for n in project['nodes']
                   if n['stage'] != '자재' and not n.get('reuse_existing', False)}
        rows = json.loads(bom_json)
        db['bom'] = [r for r in db['bom'] if r['parent_code'] not in parents]
        db['routes'] = [r for r in db['routes'] if r['parent_code'] not in parents]
        for row in json.loads(routes_json):
            db['routes'].append(dict(zip(('parent_code', 'parent_name', 'route_type', 'route_code',
                                         'receipt_warehouse', 'use_status'), row)))
        db.setdefault('saved_items', {}).update({row[0]: row for row in json.loads(items_json)})
        for row in rows:
            fields = ('parent_code', 'parent_name', 'route_name', 'process_order', 'process_code',
                      'child_sequence', 'child_code', 'child_name', 'shared_flag', 'consumption_qty',
                      'consumption_unit', 'issue_warehouse', 'main_material_flag', 'over_issue_ratio',
                      'child_type', 'loss_rate')
            mapped = dict(zip(fields, row))
            mapped.update(route_type='대표경로', route_code=row[2])
            db['bom'].append(mapped)
    return db


def lookup_tables(db, part):
    """Export the displayed subtree as stored, without design-BOM classification."""
    from MESBomModel import ITEM_OUTPUT_HEADERS, ACCESSORY, normalized_name
    from MESDbManager import header_key
    by_parent = defaultdict(list)
    for row in db['bom']:
        by_parent[row['parent_code']].append(row)
    if not by_parent.get(part):
        raise ValueError('선택한 품번에 저장된 BOM이 없습니다.')
    parents, parts, visited = [], [], set()
    def walk(code, ancestors):
        if code in ancestors:
            raise ValueError(f'{code}: 순환 참조가 있어 저장할 수 없습니다.')
        if code not in parts:
            parts.append(code)
        if code in visited:
            return
        visited.add(code)
        if by_parent.get(code):
            parents.append(code)
        for row in by_parent.get(code, []):
            walk(row['child_code'], ancestors | {code})
    walk(part, set())
    accessories = {code for code in parts if code in db.get('accessory_parts', set())
                   or normalized_name(db['items'].get(code, {}).get('part_name', '')) in ('ACCESSORYSET', 'ACCESSORIESSET')
                   or any(r['parent_code'] == code and r['route_code'] == ACCESSORY for r in db['routes'])}
    accessory_children = {r['child_code'] for code in accessories for r in by_parent.get(code, [])}
    routes, bom = [], []
    for parent in parents:
        stored_routes = [r for r in db['routes'] if r['parent_code'] == parent]
        for row in stored_routes:
            routes.append([parent, '', row.get('route_type', ''), ACCESSORY if parent in accessories else row['route_code'],
                           '현장창고' if parent in accessories else row.get('receipt_warehouse', ''), row.get('use_status', '사용')])
        for row in by_parent[parent]:
            route = ACCESSORY if parent in accessories else row.get('route_code') or row.get('route_name', '')
            bom.append([parent, '', route, row.get('process_order', 1),
                        ACCESSORY if parent in accessories else row.get('process_code', route.split('>')[0]), row.get('child_sequence', ''),
                        row['child_code'], '', row.get('shared_flag', '사용'), row.get('consumption_qty', ''),
                        row.get('consumption_unit', ''), row.get('issue_warehouse', ''),
                        '미사용', row.get('over_issue_ratio', ''), '메인', row.get('loss_rate', '')])
    primary = {'품명': 'part_name', '품목유형': 'item_type', '품목구분': 'item_category',
               '사용유무': 'use_status', '입고창고명': 'receipt_warehouse', '출고창고명': 'issue_warehouse'}
    items = []
    for code in parts:
        if code in db.get('saved_items', {}):
            items.append(list(db['saved_items'][code]))
            if code in accessories | accessory_children:
                items[-1][-1] = ACCESSORY
            if code in accessories:
                items[-1][ITEM_OUTPUT_HEADERS.index('입고창고명')] = '현장창고'
            continue
        info = db['items'].get(code, {})
        raw = {header_key(k): v for k, v in json.loads(info.get('raw_json') or '{}').items()}
        items.append([code] + [info.get(primary[h], '') if h in primary else raw.get(header_key(h), '')
                               for h in ITEM_OUTPUT_HEADERS[1:]])
        if code in accessories | accessory_children:
            items[-1][-1] = ACCESSORY
        if code in accessories:
            items[-1][ITEM_OUTPUT_HEADERS.index('입고창고명')] = '현장창고'
    return routes, bom, items


def export_lookup(db, part, output, sheets):
    from MESBomExport import mes_output_paths
    from MESBomModel import Project, export_xlsx
    paths = mes_output_paths(output, sheets)
    if not paths:
        raise ValueError('저장할 MES 항목을 하나 이상 체크하세요.')
    tables = lookup_tables(db, part)
    export_xlsx(Project(), db, next(iter(paths.values())), sheet_outputs=paths, tables_override=tables)
    return paths


def search_parents(db, query):
    query = query.strip().casefold()
    parents = {row['parent_code'] for row in db.get('bom', [])}
    return sorted((part for part in parents if query in part.casefold()),
                  key=lambda part: (part.casefold() != query, part))


def bom_tree(db, part):
    by_parent = defaultdict(list)
    for row in db.get('bom', []):
        by_parent[row['parent_code']].append(row)

    def expand(code, ancestors):
        result = []
        if code in ancestors:
            return [{'part': code, 'quantity': '', 'route': '', 'issue': '',
                     'note': '순환 참조: 조회 중단', 'children': []}]
        groups = defaultdict(list)
        for row in by_parent.get(code, []):
            groups[(row.get('route_type', ''), row.get('route_code') or row.get('route_name', ''))].append(row)
        for (route_type, route), rows in groups.items():
            children = []
            for row in rows:
                child = row['child_code']
                children.append({'part': child, 'quantity': row.get('consumption_qty', ''),
                                 'route': route, 'issue': row.get('issue_warehouse', ''),
                                 'note': row.get('child_name', ''),
                                 'children': expand(child, ancestors | {code})})
            if len(groups) > 1:
                result.append({'part': f'[{route_type or "경로"}] {route}', 'quantity': '',
                               'route': route, 'issue': '', 'note': '경로별 구성', 'children': children})
            else:
                result.extend(children)
        return result

    return expand(part, set())
