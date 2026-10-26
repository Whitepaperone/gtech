"""MES 등록 예정 BOM. MES 실적/확인 DB를 변경하지 않는 독립 편집 모델."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from decimal import Decimal, InvalidOperation
import json
import math
from pathlib import Path
import re
import sqlite3
import sys
import uuid
from datetime import datetime
import hashlib
from contextlib import contextmanager

LOCAL = Path(__file__).resolve().parent / '.local-python'
if LOCAL.is_dir():
    sys.path.insert(0, str(LOCAL))

from BomUploadCommon import split_path
from MESDbManager import BOM_HEADERS, ROUTE_HEADERS, DEFAULT_DB, production_parent

FINISH, TANK, CORE, MATERIAL, ACCESSORY = '완성조립', 'TANK', 'CORE', '자재', 'ACCESSORY SET'
ROUTES = {FINISH: ['완성조립'], TANK: ['용접>Leak Test', 'TANK조립&Leak Test'],
          CORE: ['CORE조립>BRAZING', 'CORE조립>가열로'], ACCESSORY: ['완성조립']}
TANK_WAREHOUSES = ['완성조립공정 - 일반', '완성조립공정 - 특수품', '완성조립공정 - 클라크', '완성조립공정 - G2']
EXTERNAL_WAREHOUSES = ['한국라디에터 사외창고', '차세대 사외창고']
ISSUE_WAREHOUSES = ['원자재창고', '현장창고', '출하창고'] + TANK_WAREHOUSES + EXTERNAL_WAREHOUSES


def normalized_name(value):
    return re.sub(r"[\s'’`._-]+", '', str(value or '')).upper()


def read_db(path):
    path = Path(path).resolve()
    if not path.exists():
        raise ValueError('MES DB 파일을 찾을 수 없습니다.')
    conn = sqlite3.connect(path.as_uri() + '?mode=ro', uri=True)
    conn.row_factory = sqlite3.Row
    try:
        tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        def records(table):
            return [dict(r) for r in conn.execute('SELECT * FROM ' + table)] if table in tables else []
        items = {r['part_code']: r for r in records('mes_item_master')}
        return {'items': items, 'routes': records('mes_routes'), 'bom': records('mes_bom'),
                'excluded': {r['part_code'] for r in records('mes_excluded_parts')}}
    finally:
        conn.close()


def source_items(path, kind, sheet=None):
    if kind == '취탈리스트':
        from ChangeListParser import parse_change_list
        items = parse_change_list(path, sheet)
    elif kind == 'PDM':
        from PdmBomParser import parse_pdm_bom
        items = parse_pdm_bom(path, sheet)
    else:
        raise ValueError('입력 종류는 취탈리스트 또는 PDM이어야 합니다.')
    # 품명은 DB가 우선이다. 원본에서 찾을 수 있는 품명도 보조 정보로 수집한다.
    from openpyxl import load_workbook
    from PdmBomParser import workbook_path_for_openpyxl
    converted, remove = workbook_path_for_openpyxl(path)
    names = {}
    wb = None
    try:
        wb = load_workbook(converted, read_only=True, data_only=True)
        ws = wb[sheet] if sheet else wb.active
        part_columns, name_columns = [], []
        for row in ws.iter_rows():
            keys = [normalized_name(c.value) for c in row]
            parts = [i for i, k in enumerate(keys) if k in ('PARTNUMBER', 'PARTNO', 'IDPARTNUMBER', 'ID(PARTNUMBER)', 'ID', '품번', '품목번호')]
            labels = [i for i, k in enumerate(keys) if k in ('NAME', 'PARTNAME', 'DESCRIPTION', '품명', '품목명')]
            if parts and labels:
                part_columns, name_columns = parts, labels
                continue
            for p in part_columns:
                if p >= len(row):
                    continue
                following = [n for n in name_columns if n > p]
                n = min(following) if following else min(name_columns, key=lambda n: abs(n - p))
                if n < len(row) and row[p].value and row[n].value:
                    names[str(row[p].value).strip()] = str(row[n].value).strip()
    finally:
        if wb is not None:
            wb.close()
        if remove:
            converted.unlink(missing_ok=True)
    return items, names


@dataclass
class Node:
    id: str
    parent: str | None
    part: str
    name: str
    stage: str
    quantity: str = '1'
    unit: str = 'EA'
    route: str = ''
    receipt: str = ''
    issue: str = ''
    source_path: str = ''
    notes: str = ''


@dataclass
class Project:
    nodes: list[Node] = field(default_factory=list)
    omitted: list[str] = field(default_factory=list)
    source: str = ''
    kind: str = ''
    review: list[dict] = field(default_factory=list)
    reference: str = ''

    def get(self, node_id):
        return next(n for n in self.nodes if n.id == node_id)

    def children(self, node_id):
        return [n for n in self.nodes if n.parent == node_id]

    def move(self, node_id, target_id):
        node, target = self.get(node_id), self.get(target_id)
        if node.parent is None and node.stage != ACCESSORY:
            raise ValueError('완성품 루트는 이동할 수 없습니다.')
        if target.stage == MATERIAL:
            target = self.get(target.parent)
        cursor = target
        while cursor:
            if cursor.id == node.id:
                raise ValueError('자기 자신 또는 자기 하위 품목으로 이동할 수 없습니다.')
            cursor = self.get(cursor.parent) if cursor.parent else None
        allowed = {TANK: {FINISH}, CORE: {TANK}, ACCESSORY: {FINISH}, MATERIAL: {FINISH, TANK, CORE, ACCESSORY}}
        if target.stage not in allowed.get(node.stage, set()):
            raise ValueError('TANK는 완성조립 아래, CORE는 TANK 아래에 배치하세요.')
        node.parent = target.id
        # 이동 시 수량은 절대 곱하거나 나누지 않는다.

    def delete(self, node_id, promote=False):
        node = self.get(node_id)
        if node.parent is None and node.stage != ACCESSORY:
            raise ValueError('완성품 루트는 삭제할 수 없습니다.')
        ids = {node_id}
        if promote:
            promote_parent = node.parent
            if node.stage == ACCESSORY and promote_parent is None:
                promote_parent = next(n.id for n in self.nodes if n.stage == FINISH)
            for child in self.children(node_id):
                child.parent = promote_parent
        else:
            changed = True
            while changed:
                previous = len(ids)
                ids.update(n.id for n in self.nodes if n.parent in ids)
                changed = len(ids) != previous
        self.nodes = [n for n in self.nodes if n.id not in ids]

    def to_json(self):
        return json.dumps({'format': 1, **asdict(self)}, ensure_ascii=False, indent=2)

    @classmethod
    def from_json(cls, content):
        data = json.loads(content)
        if data.get('format') != 1:
            raise ValueError('지원하지 않는 편집 파일 형식입니다.')
        result = cls([Node(**n) for n in data['nodes']], data.get('omitted', []), data.get('source', ''), data.get('kind', ''), data.get('review', []), data.get('reference', ''))
        ids = {n.id for n in result.nodes}
        if len(ids) != len(result.nodes) or any(n.parent and n.parent not in ids for n in result.nodes):
            raise ValueError('편집 파일의 품목 연결이 손상되었습니다.')
        for node in result.nodes:
            visited = set()
            cursor = node
            while cursor:
                if cursor.id in visited:
                    raise ValueError('편집 파일에 순환 연결이 있습니다.')
                visited.add(cursor.id)
                cursor = result.get(cursor.parent) if cursor.parent else None
        return result

    def resolve_review(self, review_id, parent_id=None, exclude=False):
        entry = next(r for r in self.review if r['id'] == review_id)
        active = next((n for n in self.nodes if n.id == entry.get('active_id')), None)
        if exclude:
            if active:
                self.delete(active.id)
            entry['decision'] = '제외'
        elif active:
            entry['decision'] = '포함 확인'
        else:
            node = Node(**entry['node'])
            node.id = uuid.uuid4().hex
            if node.stage == ACCESSORY and not parent_id:
                node.parent = None
            else:
                parent = self.get(parent_id) if parent_id else next(n for n in self.nodes if n.stage == FINISH)
                if parent.stage == FINISH:
                    source_parent = next((r for r in self.review if r['node']['id'] == node.parent and r.get('active_id')), None)
                    if source_parent:
                        parent = self.get(source_parent['active_id'])
                node.parent = parent.id
            self.nodes.append(node)
            entry['active_id'] = node.id
            entry['decision'] = '추가'


def classify(part, name, has_children, root=False):
    if root:
        return FINISH, ''
    label = normalized_name(name)
    if 'ACCESSORYSET' in label or 'ACCESSORIESSET' in label:
        return ACCESSORY, ''
    if 'CORE' in label and ('ASSY' in label or 'ASSEMBLY' in label):
        return CORE, ''
    if any(token in label for token in ('RADIATORASSY', 'RADASSY', 'CACASSY')):
        return TANK, ''
    if has_children and part.removeprefix('S-').startswith(('I-', 'IA', 'IC')) and not label:
        return TANK, '품명 없음: I 계열을 TANK 후보로 배치. CORE 여부 확인 필요'
    if 'ASSY' in label or 'ASSEMBLY' in label or has_children:
        return None, '설계 중간 ASSY 생략'
    return MATERIAL, ''


def configure_node(node, db):
    info = db['items'].get(node.part, {})
    if node.stage != MATERIAL:
        prefix = node.part.removeprefix('S-')
        node.route = (ROUTES[CORE][1] if node.stage == CORE and prefix.startswith('IC') else ROUTES[node.stage][0])
        candidates = [r for r in db['routes'] if r['parent_code'] == node.part and r['route_type'] == '대표경로' and r['use_status'] == '사용']
        compatible = [r for r in candidates if node.stage == ACCESSORY or r['route_code'] in ROUTES[node.stage]]
        if len(compatible) == 1:
            node.route = compatible[0]['route_code']
            node.receipt = compatible[0]['receipt_warehouse']
        else:
            node.notes = '; '.join(filter(None, [node.notes, '경로 자동 제안: 확인 필요']))
        node.receipt = '출하창고' if node.stage in (FINISH, ACCESSORY) else '현장창고'
    node.issue = info.get('issue_warehouse', '')
    if node.issue not in ISSUE_WAREHOUSES:
        node.issue = '원자재창고'
    label = normalized_name(node.name)
    if 'MATERIAL' in label and any(k in label for k in ('SIDEPLATE', 'TUBE', 'HEADER')):
        if node.issue not in EXTERNAL_WAREHOUSES:
            node.issue = EXTERNAL_WAREHOUSES[0]
            node.notes = '; '.join(filter(None, [node.notes, '원소재 사외창고 자동 제안: 한국라디에터/차세대 확인']))
    try:
        unit = json.loads(info.get('raw_json', '{}')).get('재고단위', '')
    except (ValueError, TypeError):
        unit = ''
    node.unit = 'kg' if str(unit).lower() == 'kg' or node.part.startswith('J') else 'EA'


def build_project(items, db, names=None):
    names = names or {}
    project = Project()
    records = []
    for item in items:
        parts = tuple(split_path(item.path))
        if parts:
            records.append((item, parts))
    roots = [r for r in records if str(r[0].level) in ('0', '0.0') or len(r[1]) == 1]
    if len(roots) != 1:
        raise ValueError('0레벨 완성품이 정확히 하나 있어야 합니다. 원본의 완성품 범위/시트를 확인하세요.')
    root_path = roots[0][1]
    if any(p[:len(root_path)] != root_path for _, p in records):
        raise ValueError('완성품 밖으로 연결된 원본 경로가 있습니다.')
    lookup = {}
    blocked = []
    # 부모가 먼저 오지 않는 입력에도 원본 경로를 기준으로 배치한다.
    for item, path in sorted(records, key=lambda row: len(row[1])):
        if path in lookup:
            raise ValueError('같은 원본 경로가 반복됩니다: ' + ' > '.join(path))
        if any(path[:len(b)] == b for b in blocked):
            project.omitted.append(f'{item.part_number}: 미사용/제외 상위 품목의 하위')
            continue
        part = str(item.part_number).strip()
        info = db['items'].get(part, {})
        auxiliary = any(normalized_name(info.get(k, '')) in ('부재료', '부자재') for k in ('item_type', 'item_category'))
        if info.get('use_status') == '미사용' or part in db['excluded'] or auxiliary:
            if path == root_path:
                raise ValueError('완성품이 MES 미사용 또는 제외 품번입니다.')
            blocked.append(path)
            project.omitted.append(f'{part}: MES 미사용/제외 품번/부재료·부자재')
            continue
        name = info.get('part_name') or names.get(part, '')
        has_children = any(other[:len(path)] == path and len(other) > len(path) for _, other in records)
        stage, note = classify(part, name, has_children, path == root_path)
        db_stages = {s for r in db['routes'] if r['parent_code'] == part and r['use_status'] == '사용'
                     and r['route_type'] == '대표경로' for s, options in ROUTES.items() if r['route_code'] in options}
        if path != root_path and len(db_stages) == 1 and (stage is None or note):
            candidate = next(iter(db_stages))
            if candidate in (TANK, CORE):
                stage, note = candidate, 'DB 대표경로로 생산 단계 확인'
        if stage is None:
            project.omitted.append(f'{part} {name}: 중간 ASSY 생략 (하위 수량 그대로)')
            continue
        parent = next((lookup[path[:length]] for length in range(len(path) - 1, 0, -1) if path[:length] in lookup), None)
        node = Node(uuid.uuid4().hex, parent.id if parent else None, part, name or ('COOLING MODULE' if stage == FINISH else ''),
                    stage, str(item.quantity), source_path=' > '.join(path), notes=note)
        configure_node(node, db)
        if not info:
            node.notes = '; '.join(filter(None, [node.notes, 'MES 품목 등록 확인 필요']))
        project.nodes.append(node)
        lookup[path] = node
    root = next(n for n in project.nodes if n.stage == FINISH)
    tanks = [n for n in project.nodes if n.stage == TANK]
    for node in project.nodes:
        if node.stage == TANK:
            node.parent = root.id
            node.issue = TANK_WAREHOUSES[0]
        elif node.stage == ACCESSORY:
            node.parent = None
        elif node.stage == CORE and project.get(node.parent).stage != TANK:
            if len(tanks) == 1:
                node.parent = tanks[0].id
                node.notes += '; 유일한 TANK 아래 배치: 위치 확인 필요'
            else:
                node.notes += '; 연결할 TANK 선택 필요'
        if node.parent:
            parent = project.get(node.parent)
            hints = {b['issue_warehouse'] for b in db['bom'] if b['parent_code'] == parent.part and b['child_code'] == node.part and b['issue_warehouse']}
            if len(hints) == 1 and node.stage != TANK:
                hint = next(iter(hints))
                if hint in ISSUE_WAREHOUSES:
                    node.issue = hint
    return project


def output_tables(project, db):
    errors, warnings, route_rows, bom_rows = [], [], [], []
    roots = [n for n in project.nodes if n.parent is None and n.stage != ACCESSORY]
    if len(roots) != 1 or roots[0].stage != FINISH:
        errors.append('완성조립 루트는 하나여야 합니다.')
    definitions = {}
    for node in project.nodes:
        info = db['items'].get(node.part, {})
        if not node.part:
            errors.append('품번이 비어 있습니다.')
        auxiliary = any(normalized_name(info.get(k, '')) in ('부재료', '부자재') for k in ('item_type', 'item_category'))
        if info.get('use_status') == '미사용' or node.part in db['excluded'] or auxiliary:
            errors.append(f'{node.part}: MES 미사용/제외 품번')
        if not info:
            warnings.append(f'{node.part}: MES 품목 등록 확인 필요')
        if node.notes:
            warnings.append(f'{node.part}: {node.notes}')
        if node.parent:
            parent = project.get(node.parent)
            allowed = {TANK: {FINISH}, CORE: {TANK}, ACCESSORY: {FINISH}, MATERIAL: {FINISH, TANK, CORE, ACCESSORY}}
            if parent.stage not in allowed.get(node.stage, set()):
                errors.append(f'{node.part}: {node.stage} 단계의 상위 위치를 수정하세요.')
            try:
                qty = Decimal(node.quantity.replace(',', ''))
                if not qty.is_finite() or qty <= 0 or not math.isfinite(float(qty)):
                    raise InvalidOperation
            except (InvalidOperation, ValueError):
                errors.append(f'{node.part}: 소진수량은 0보다 큰 숫자여야 합니다.')
            if node.unit not in ('EA', 'kg'):
                errors.append(f'{node.part}: 단위는 EA 또는 kg를 선택하세요.')
            if node.issue not in ISSUE_WAREHOUSES:
                errors.append(f'{node.part}: 허용된 출고창고를 선택하세요.')
            if node.stage == TANK and node.issue not in TANK_WAREHOUSES:
                errors.append(f'{node.part}: 완성조립 출고창고 4종 중 선택하세요.')
        if node.stage == MATERIAL:
            if project.children(node.id):
                errors.append(f'{node.part}: 자재 아래 하위 품목이 있습니다. 단계를 수정하세요.')
            continue
        if not node.route or (node.stage != ACCESSORY and node.route not in ROUTES.get(node.stage, [])):
            errors.append(f'{node.part}: {node.stage} 경로코드를 선택하세요.')
        if not node.receipt:
            errors.append(f'{node.part}: 입고창고를 입력하세요.')
        if node.stage in (FINISH, ACCESSORY) and node.receipt not in ('출하창고', '출하-악세서리'):
            errors.append(f'{node.part}: 완성품 입고창고는 출하창고여야 합니다.')
        if node.stage in (TANK, CORE) and node.receipt != '현장창고':
            errors.append(f'{node.part}: TANK/CORE 입고창고는 현장창고여야 합니다.')
        if production_parent(node.part, node.route) != node.part:
            errors.append(f'{node.part}: 생산용 S- 품번 확인 필요')
        children = project.children(node.id)
        if not children:
            warnings.append(f'{node.part}: 하위 구성 없음')
        signature = (node.route, node.receipt, tuple(sorted((c.part, c.quantity, c.unit, c.issue) for c in children)))
        if node.part in definitions:
            if definitions[node.part] != signature:
                errors.append(f'{node.part}: 같은 생산품번의 경로/하위 구성이 서로 다릅니다.')
            continue
        definitions[node.part] = signature
        route_rows.append([node.part, '', '대표경로', node.route, '출하창고' if node.receipt == '출하-악세서리' else node.receipt, '사용'])
        for sequence, child in enumerate(children, 1):
            try:
                quantity = float(Decimal(child.quantity.replace(',', '')))
            except (InvalidOperation, ValueError):
                quantity = 0
            bom_rows.append([node.part, '', node.route, 1, node.route.split('>')[0].strip(), sequence,
                             child.part, '', '사용', quantity, child.unit, child.issue, '', '', '', ''])
    pending = sum(r.get('decision', '미검토') == '미검토' for r in project.review)
    if pending:
        warnings.append(f'참고/최종 구성 차이 미검토 {pending}건: 검토 목록에서 확인하세요.')
    return route_rows, bom_rows, list(dict.fromkeys(errors)), list(dict.fromkeys(warnings))


BACKUP_SCHEMA = '''CREATE TABLE IF NOT EXISTS mes_bom_draft_backups (
    id INTEGER PRIMARY KEY, saved_at TEXT NOT NULL, output_path TEXT NOT NULL,
    source_file TEXT NOT NULL, reference_part TEXT NOT NULL, project_json TEXT NOT NULL,
    routes_json TEXT NOT NULL, bom_json TEXT NOT NULL, xlsx_blob BLOB NOT NULL,
    sha256 TEXT NOT NULL, status TEXT NOT NULL)'''


@contextmanager
def backup_connection(path):
    conn = sqlite3.connect(path)
    try:
        with conn:
            yield conn
    finally:
        conn.close()


def list_backups(db_path):
    with backup_connection(db_path) as conn:
        conn.execute(BACKUP_SCHEMA)
        return conn.execute('SELECT id,saved_at,output_path,reference_part,status FROM mes_bom_draft_backups ORDER BY id DESC').fetchall()


def load_backup(db_path, backup_id):
    with backup_connection(db_path) as conn:
        row = conn.execute('SELECT project_json FROM mes_bom_draft_backups WHERE id=?', (backup_id,)).fetchone()
        if not row:
            raise ValueError('선택한 백업이 없습니다.')
        return Project.from_json(row[0])


def export_xlsx(project, db, output, backup_db=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    routes, bom, errors, warnings = output_tables(project, db)
    if errors:
        raise ValueError('\n'.join(errors))
    target = Path(output).resolve()
    if target.suffix.lower() != '.xlsx':
        raise ValueError('xlsx 파일로 저장하세요.')
    if project.source and target == Path(project.source).resolve():
        raise ValueError('원본과 다른 파일로 저장하세요.')
    book = Workbook()
    book.remove(book.active)
    for title, headers, rows in [('경로유형정보', ROUTE_HEADERS, routes), ('BOM정보', BOM_HEADERS, bom)]:
        ws = book.create_sheet(title)
        ws.append(headers)
        for row in rows:
            ws.append(row)
        for row in ws:
            for cell in row:
                if isinstance(cell.value, str):
                    cell.data_type = 's'
                cell.font = Font(name='맑은 고딕', size=10)
                cell.alignment = Alignment(vertical='center')
        for cell in ws[1]:
            cell.font = Font(name='맑은 고딕', bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='254B64')
            cell.alignment = Alignment(wrap_text=True, vertical='center')
        for col in range(1, len(headers) + 1):
            width = max(len(str(ws.cell(r, col).value or '')) for r in range(1, min(ws.max_row, 200) + 1))
            ws.column_dimensions[get_column_letter(col)].width = min(48, max(16, width * 1.6))
        ws.row_dimensions[1].height = 32
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
    temp = target.with_name(target.stem + '.' + uuid.uuid4().hex + '.tmp.xlsx')
    backup_id = None
    try:
        book.save(temp)
        if backup_db is not None:
            if not Path(backup_db).is_file():
                raise ValueError('백업할 MES DB 파일이 없습니다.')
            payload = temp.read_bytes()
            with backup_connection(backup_db) as conn:
                conn.execute(BACKUP_SCHEMA)
                backup_id = conn.execute('INSERT INTO mes_bom_draft_backups(saved_at,output_path,source_file,reference_part,project_json,routes_json,bom_json,xlsx_blob,sha256,status) '
                                         'VALUES(?,?,?,?,?,?,?,?,?,?)',
                                         (datetime.now().astimezone().isoformat(timespec='seconds'), str(target), project.source, project.reference,
                                          project.to_json(), json.dumps(routes, ensure_ascii=False), json.dumps(bom, ensure_ascii=False), payload,
                                          hashlib.sha256(payload).hexdigest(), '파일 반영 대기')).lastrowid
        # DB 백업 성공 후에만 최종 파일을 교체한다.
        temp.replace(target)
        if backup_id is not None:
            with backup_connection(backup_db) as conn:
                conn.execute("UPDATE mes_bom_draft_backups SET status='저장 완료' WHERE id=?", (backup_id,))
    except Exception:
        if backup_id is not None:
            with backup_connection(backup_db) as conn:
                conn.execute("UPDATE mes_bom_draft_backups SET status='파일 저장 확인 필요' WHERE id=?", (backup_id,))
        raise
    finally:
        book.close()
        temp.unlink(missing_ok=True)
    return len(routes), len(bom), warnings
