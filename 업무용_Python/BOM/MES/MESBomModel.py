"""MES 등록 예정 BOM. MES 실적/확인 DB를 변경하지 않는 독립 편집 모델."""
from __future__ import annotations

# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))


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
from SqlitePaths import readonly_uri

LOCAL = Path(__file__).resolve().parent / '.local-python'
if LOCAL.is_dir():
    sys.path.insert(0, str(LOCAL))

from BomUploadCommon import split_path
from MESDbManager import BOM_HEADERS, ROUTE_HEADERS, DEFAULT_DB, production_parent, header_key

FINISH, TANK, CORE, MATERIAL, ACCESSORY = '완성조립', 'TANK', 'CORE', '자재', '출하-액세사리'
ROUTES = {FINISH: ['완성조립'], TANK: ['용접>Leak Test', 'TANK조립&Leak Test'],
          CORE: ['CORE조립>BRAZING', 'CORE조립>가열로'], ACCESSORY: [ACCESSORY]}
TANK_WAREHOUSES = ['완성조립공정 - 일반', '완성조립공정 - 특수품', '완성조립공정 - 클라크', '완성조립공정 - G2']
EXTERNAL_WAREHOUSES = ['한국라디에터 사외창고', '차세대 사외창고']
ISSUE_WAREHOUSES = ['원자재창고', '현장창고', '출하창고'] + TANK_WAREHOUSES + EXTERNAL_WAREHOUSES
ITEM_OUTPUT_HEADERS = ['품목코드', '품명', '품목유형', '품목구분', '사용유무', '재고단위',
                       '입고창고명', '출고창고명', '로트크기', '개별번호사용유무', '생산로트룰',
                       '그룹로트룰', '리드타임', '일일생산량', '비고']
PROCESS_REMARKS = ['CU 용접', 'AL 용접', 'TANK 조립']


def normalized_name(value):
    return re.sub(r"[\s'’`._-]+", '', str(value or '')).upper()


def item_block_reason(part, db, exclusions=(), accessory=False):
    info = db['items'].get(part, {})
    if info.get('use_status') == '미사용':
        return 'MES 미사용 품번'
    if not accessory:
        if part in db['excluded'] or part in exclusions:
            return 'MES BOM 자동 구성 제외 품번'
        if any(normalized_name(info.get(k, '')) in ('부재료', '부자재') for k in ('item_type', 'item_category')):
            return 'MES BOM 제외 부재료·부자재'
    return ''


def read_db(path):
    path = Path(path).resolve()
    if not path.exists():
        raise ValueError('MES DB 파일을 찾을 수 없습니다.')
    conn = sqlite3.connect(readonly_uri(path), uri=True)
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
        part_columns, name_columns, remark_columns = [], [], []
        source_remarks = {}
        for row in ws.iter_rows():
            keys = [normalized_name(c.value) for c in row]
            parts = [i for i, k in enumerate(keys) if k in ('PARTNUMBER', 'PARTNO', 'IDPARTNUMBER', 'ID(PARTNUMBER)', 'ID', '품번', '품목번호')]
            labels = [i for i, k in enumerate(keys) if k in ('NAME', 'PARTNAME', 'DESCRIPTION', '품명', '품목명')]
            if parts:
                part_columns, name_columns = parts, labels
                remark_columns = [i for i, k in enumerate(keys) if k in ('REMARK', 'REMARKS', 'REAMARK', '비고', '규격')]
                continue
            for p in part_columns:
                if p >= len(row):
                    continue
                following = [n for n in name_columns if n > p]
                n = min(following) if following else min(name_columns, key=lambda n: abs(n - p)) if name_columns else len(row)
                if n < len(row) and row[p].value and row[n].value:
                    names[str(row[p].value).strip()] = str(row[n].value).strip()
                stop = next((c for c in part_columns if c > p), len(row))
                remarks = [c for c in remark_columns if p < c < stop]
                if row[p].value and remarks:
                    source_remarks[str(row[p].value).strip()] = str(row[remarks[0]].value or '').strip()
    finally:
        if wb is not None:
            wb.close()
        if remove:
            converted.unlink(missing_ok=True)
    for item in items:
        item.source_remark = source_remarks.get(item.part_number, '')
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
    reuse_existing: bool = False
    remark: str = ''

    def __post_init__(self):
        if self.stage in ('ACCESSORY SET', ACCESSORY):
            self.stage = ACCESSORY
            self.route = ACCESSORY
            self.receipt = '현장창고'
            self.remark = ACCESSORY


@dataclass
class Project:
    nodes: list[Node] = field(default_factory=list)
    omitted: list[str] = field(default_factory=list)
    source: str = ''
    kind: str = ''
    review: list[dict] = field(default_factory=list)
    reference: str = ''
    exclusions: dict[str, str] = field(default_factory=dict)
    source_sheet: str = ''
    side_plate_checks: list[dict] = field(default_factory=list)

    def get(self, node_id):
        return next(n for n in self.nodes if n.id == node_id)

    def children(self, node_id):
        return [n for n in self.nodes if n.parent == node_id]

    def primary_root(self):
        roots = self.children(None)
        return next((n for n in roots if n.stage != ACCESSORY), roots[0] if roots else None)

    def accessory_context(self, node_id):
        visited = set()
        while node_id and node_id not in visited:
            visited.add(node_id)
            node = self.get(node_id)
            if node.stage == ACCESSORY:
                return True
            node_id = node.parent
        return False

    def make_accessory_root(self, node_id):
        node = self.get(node_id)
        node.stage = ACCESSORY
        node.route = ACCESSORY
        node.receipt = '현장창고'
        node.remark = ACCESSORY
        node.parent = None
        return node

    def move(self, node_id, target_id):
        node, target = self.get(node_id), self.get(target_id)
        if node.parent is None and node.stage != ACCESSORY:
            raise ValueError('완성품 루트는 이동할 수 없습니다.')
        if target.stage == MATERIAL:
            target = self.get(target.parent)
        if target.reuse_existing:
            raise ValueError('기존 DB BOM 유지 품목에는 하위를 추가하지 않습니다. 변경 대상으로 전환하세요.')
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

    def shift_sibling(self, node_id, offset):
        """Move one place among siblings without changing the hierarchy."""
        node = self.get(node_id)
        siblings = self.children(node.parent)
        index = siblings.index(node)
        target_index = index + offset
        if not 0 <= target_index < len(siblings):
            return False
        target = siblings[target_index]
        self.nodes.remove(node)
        self.nodes.insert(self.nodes.index(target) + int(offset > 0), node)
        return True

    def reorder(self, node_id, target_id, after=False):
        """Place a subtree before/after a row, preserving its descendants."""
        if node_id == target_id:
            return
        node, target = self.get(node_id), self.get(target_id)
        if target.parent is None:
            if node.stage != ACCESSORY:
                raise ValueError('최상위 앞뒤에는 ACCESSORY SET만 별도 구성으로 배치할 수 있습니다.')
            node.parent = None
        else:
            self.move(node_id, target.parent)
        self.nodes.remove(node)
        index = self.nodes.index(target) + int(after)
        self.nodes.insert(index, node)

    def delete(self, node_id, promote=False):
        node = self.get(node_id)
        if node.parent is None and node.stage != ACCESSORY:
            raise ValueError('완성품 루트는 삭제할 수 없습니다.')
        ids = {node_id}
        if promote:
            promote_parent = node.parent
            if node.stage == ACCESSORY and promote_parent is None:
                primary = next((n for n in self.nodes if n.parent is None and n.stage != ACCESSORY), None)
                if primary is None:
                    raise ValueError('단독 ACCESSORY SET은 생략할 수 없습니다. 하위 포함 삭제를 사용하세요.')
                promote_parent = primary.id
            for child in self.children(node_id):
                child.parent = promote_parent
        else:
            changed = True
            while changed:
                previous = len(ids)
                ids.update(n.id for n in self.nodes if n.parent in ids)
                changed = len(ids) != previous
        self.nodes = [n for n in self.nodes if n.id not in ids]

    def exclude(self, node_id):
        node = self.get(node_id)
        part = node.part
        self.delete(node_id)
        if part:
            self.exclusions[part] = 'MES BOM 편집기에서 사용자가 제외'
            self.omitted.append(f'{part}: 이후 자동 구성 제외 기억 (엑셀 저장 시 DB 반영)')

    def to_json(self):
        return json.dumps({'format': 1, **asdict(self)}, ensure_ascii=False, indent=2)

    @classmethod
    def from_json(cls, content):
        data = json.loads(content)
        if data.get('format') != 1:
            raise ValueError('지원하지 않는 편집 파일 형식입니다.')
        result = cls([Node(**n) for n in data['nodes']], data.get('omitted', []), data.get('source', ''), data.get('kind', ''), data.get('review', []), data.get('reference', ''), data.get('exclusions', {}), data.get('source_sheet', ''), data.get('side_plate_checks', []))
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
                parent = self.get(parent_id) if parent_id else self.primary_root()
                if parent.stage == FINISH:
                    source_parent = next((r for r in self.review if r['node']['id'] == node.parent and r.get('active_id')), None)
                    if source_parent:
                        parent = self.get(source_parent['active_id'])
                if parent.reuse_existing:
                    raise ValueError('기존 DB BOM 유지 품목에는 하위를 추가할 수 없습니다.')
                node.parent = parent.id
            self.nodes.append(node)
            entry['active_id'] = node.id
            entry['decision'] = '추가'


def classify(part, name, has_children, root=False):
    label = normalized_name(name)
    if root:
        stage, note = classify(part, name, has_children)
        return (stage, note) if stage in (TANK, ACCESSORY) else (FINISH, '')
    if 'ACCESSORYSET' in label or 'ACCESSORIESSET' in label or label == normalized_name(ACCESSORY):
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
        compatible = [r for r in candidates if r['route_code'] in ROUTES[node.stage]]
        if not compatible and node.stage != ACCESSORY:
            standard_routes = {code for options in ROUTES.values() for code in options}
            compatible = [r for r in candidates if r['route_code'] not in standard_routes]
        if len(compatible) == 1:
            node.route = compatible[0]['route_code']
            node.receipt = compatible[0]['receipt_warehouse']
        else:
            node.notes = '; '.join(filter(None, [node.notes, '경로 자동 제안: 확인 필요']))
        node.receipt = '출하창고' if node.stage == FINISH else '현장창고'
        if node.stage == ACCESSORY:
            node.remark = ACCESSORY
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
    accessory_paths = [p for i, p in records if classify(str(i.part_number),
                       db['items'].get(str(i.part_number), {}).get('part_name') or names.get(str(i.part_number), ''),
                       False)[0] == ACCESSORY]
    # 부모가 먼저 오지 않는 입력에도 원본 경로를 기준으로 배치한다.
    for item, path in sorted(records, key=lambda row: len(row[1])):
        if path in lookup:
            raise ValueError('같은 원본 경로가 반복됩니다: ' + ' > '.join(path))
        if any(path[:len(b)] == b for b in blocked):
            project.omitted.append(f'{item.part_number}: 미사용/제외 상위 품목의 하위')
            continue
        part = str(item.part_number).strip()
        info = db['items'].get(part, {})
        name = info.get('part_name') or names.get(part, '')
        has_children = any(other[:len(path)] == path and len(other) > len(path) for _, other in records)
        stage, note = classify(part, name, has_children, path == root_path)
        source_stage, _ = classify(part, names.get(part, ''), has_children, path == root_path)
        if path != root_path and (stage in (None, MATERIAL) or note) and source_stage in (TANK, CORE):
            stage, note = source_stage, '원본 품명으로 생산 단계 확인'
        db_stages = {s for r in db['routes'] if r['parent_code'] == part and r['use_status'] == '사용'
                     and r['route_type'] == '대표경로' for s, options in ROUTES.items() if r['route_code'] in options}
        if len(db_stages) == 1 and (stage is None or note or (path == root_path and db_stages == {TANK})):
            candidate = next(iter(db_stages))
            if candidate in (TANK, CORE):
                stage, note = candidate, 'DB 대표경로로 생산 단계 확인'
        # 하위가 있는 설계 TANK ASSY는 실제 RADIATOR/CAC 생산 단계가 아니다.
        # 품목/경로 마스터가 있어도 중간 묶음만 풀고 가까운 생산 상위에 연결한다.
        design_tank = path != root_path and has_children and any(
            token in normalized_name(label)
            for label in (name, names.get(part, '')) for token in ('TANKASSY', 'TANKASSEMBLY'))
        if design_tank:
            stage, note = None, '설계 TANK ASSY 생략'
        accessory = any(path[:len(p)] == p for p in accessory_paths)
        reason = item_block_reason(part, db, accessory=accessory)
        if reason:
            if path == root_path:
                raise ValueError(f'{part}: {reason}')
            if reason == 'MES 미사용 품번' and stage is None and has_children:
                project.omitted.append(f'{part} {name}: 미사용 중간 ASSY만 생략 · 하위 품목은 유지 (수량 그대로)')
                continue
            blocked.append(path)
            project.omitted.append(f'{part}: {reason}')
            continue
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
    root = project.primary_root()
    from MESSidePlateCheck import is_side_plate
    for item, path in records:
        name = names.get(item.part_number) or db['items'].get(item.part_number, {}).get('part_name', '')
        if is_side_plate(name) and not item.part_number.startswith(('JA', 'JC')) and not any(path[:len(b)] == b for b in blocked):
            core = next((lookup[path[:length]] for length in range(len(path) - 1, 0, -1)
                         if path[:length] in lookup and lookup[path[:length]].stage == CORE), None)
            if core:
                project.side_plate_checks.append(dict(core_part=core.part, plate_part=item.part_number,
                    remark=getattr(item, 'source_remark', ''),
                    material_parts=[i.part_number for i, p in records if p[:len(path)] == path and len(p) > len(path)
                                    and i.part_number.startswith(('JA', 'JC'))]))
    tanks = [n for n in project.nodes if n.stage == TANK]
    for node in project.nodes:
        if node.stage == TANK and node.id != root.id:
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


def tank_process_remark(project, tank, db=None):
    if not tank.route.startswith('용접'):
        return 'TANK 조립'
    def kind(part):
        prefix = part.removeprefix('S-').upper()[:2]
        return {'C': 'CU 용접', 'A': 'AL 용접'}.get(prefix[1:2], '') if prefix.isalpha() else ''
    cores = [n for n in project.children(tank.id) if n.stage == CORE]
    groups = [
        [n.part for n in cores],
        [n.part for core in cores for n in project.children(core.id)] +
        [b['child_code'] for b in (db or {}).get('bom', []) if b['parent_code'] in {n.part for n in cores}],
        [n.part for n in project.children(tank.id)],
        [tank.part],
    ]
    for parts in groups:
        matches = {kind(p) for p in parts} - {''}
        if matches:
            return next(iter(matches)) if len(matches) == 1 else ''
    return ''


def item_remark(project, parent, child, db=None):
    if child.stage == ACCESSORY or (parent is not None and parent.stage == ACCESSORY):
        return ACCESSORY
    if child.remark and child.remark not in ('용접', '조립'):
        return child.remark
    if parent is None:
        return ''
    if parent.stage == FINISH:
        if child.stage == TANK:
            return child.issue
        warehouses = list(dict.fromkeys(n.issue for n in project.children(parent.id) if n.stage == TANK and n.issue))
        return ' / '.join(warehouses) if warehouses else TANK_WAREHOUSES[0]
    if parent.stage == TANK:
        return tank_process_remark(project, parent, db)
    return ''


def prepare_item_rows(rows, db):
    """Activate exported items, keeping the confirmed master untouched."""
    status_index = ITEM_OUTPUT_HEADERS.index('사용유무')
    result, changed = [], set()
    for source in rows:
        row = list(source)
        if str(row[status_index]).strip() == '미사용' or str(db['items'].get(row[0], {}).get('use_status', '')).strip() == '미사용':
            row[status_index] = '사용'
            changed.add(row[0])
        result.append(row)
    return result, changed


def item_upload_rows(project, db):
    """실제 편집 구성의 전체 품번을 한 번씩 출력. 미등록은 코드/비고만 채운다."""
    grouped = {}
    for node in project.nodes:
        grouped.setdefault(node.part, []).append(node)
    rows, errors = [], []
    primary = {'품명': 'part_name', '품목유형': 'item_type', '품목구분': 'item_category',
               '사용유무': 'use_status', '입고창고명': 'receipt_warehouse', '출고창고명': 'issue_warehouse'}
    for part, nodes in grouped.items():
        info = db['items'].get(part)
        try:
            raw = {header_key(k): v for k, v in json.loads((info or {}).get('raw_json', '{}')).items()}
        except (ValueError, TypeError, AttributeError):
            raw = {}
        explicit = {n.remark for n in nodes if n.remark and n.remark not in ('용접', '조립')
                    and n.stage != ACCESSORY and not (n.parent and project.get(n.parent).stage == ACCESSORY)}
        automatic = set()
        for node in nodes:
            parent = project.get(node.parent) if node.parent else None
            remark = item_remark(project, parent, node, db)
            if not remark and parent is not None and parent.stage == TANK and not explicit:
                existing = raw.get(header_key('비고'), '')
                if existing in PROCESS_REMARKS:
                    remark = existing
                else:
                    errors.append(f'{part}: CU/AL 용접 판단이 불명확합니다. 품목 비고에서 직접 선택하세요.')
            if remark:
                automatic.add(remark)
        choices = explicit or automatic
        if len(choices) > 1:
            errors.append(f'{part}: 여러 위치의 품목 비고가 다릅니다. 같은 품번의 비고를 직접 지정하세요.')
        remark = next(iter(choices)) if len(choices) == 1 else raw.get(header_key('비고'), '')
        values = [part] + [''] * (len(ITEM_OUTPUT_HEADERS) - 1)
        if info is not None:
            for i, header in enumerate(ITEM_OUTPUT_HEADERS[1:-1], 1):
                values[i] = info.get(primary[header], '') if header in primary else raw.get(header_key(header), '')
        values[-1] = remark
        if any(n.stage == ACCESSORY for n in nodes) and info is not None:
            values[ITEM_OUTPUT_HEADERS.index('입고창고명')] = '현장창고'
        rows.append(values)
    return prepare_item_rows(rows, db)[0], list(dict.fromkeys(errors))


def output_tables(project, db):
    errors, warnings, route_rows, bom_rows = [], [], [], []
    from MESSidePlateCheck import side_plate_warnings
    warnings.extend(side_plate_warnings(project, db))
    roots = [n for n in project.nodes if n.parent is None and n.stage != ACCESSORY]
    if len(roots) > 1 or (roots and roots[0].stage not in (FINISH, TANK)) or not project.children(None):
        errors.append('최상위 품목은 완성조립/TANK 하나 또는 별도 ACCESSORY SET이어야 합니다.')
    definitions = {}
    for node in project.nodes:
        info = db['items'].get(node.part, {})
        if not node.part:
            errors.append('품번이 비어 있습니다.')
        reason = item_block_reason(node.part, db, project.exclusions, project.accessory_context(node.id))
        if reason:
            errors.append(f'{node.part}: {reason}')
        if not info:
            warnings.append(f'{node.part}: MES 품목 등록 확인 필요')
        if node.notes:
            warnings.append(f'{node.part}: {node.notes}')
        if node.parent:
            parent = project.get(node.parent)
            if parent.reuse_existing:
                errors.append(f'{node.part}: 기존 DB 유지 품목 아래의 신규 구성을 제거하세요.')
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
        if node.reuse_existing:
            if project.children(node.id):
                errors.append(f'{node.part}: DB 유지 품목은 하위 구성을 추가하지 않습니다.')
            if not any(b['parent_code'] == node.part for b in db['bom']):
                errors.append(f'{node.part}: 기존 DB BOM이 없습니다. 변경 대상으로 전환해 구성하세요.')
            continue
        if node.stage == MATERIAL:
            if project.children(node.id):
                errors.append(f'{node.part}: 자재 아래 하위 품목이 있습니다. 단계를 수정하세요.')
            continue
        standard_routes = {code for options in ROUTES.values() for code in options}
        stored_custom_route = node.stage != ACCESSORY and node.route not in standard_routes and any(
            r['parent_code'] == node.part and r['route_type'] == '대표경로'
            and r['use_status'] == '사용' and r['route_code'] == node.route for r in db['routes'])
        if not node.route or (node.route not in ROUTES.get(node.stage, []) and not stored_custom_route):
            errors.append(f'{node.part}: {node.stage} 경로코드를 선택하세요.')
        if not node.receipt:
            errors.append(f'{node.part}: 입고창고를 입력하세요.')
        if node.stage == FINISH and node.receipt not in ('출하창고', '출하-악세서리'):
            errors.append(f'{node.part}: 완성품 입고창고는 출하창고여야 합니다.')
        if node.stage in (TANK, CORE, ACCESSORY) and node.receipt != '현장창고':
            errors.append(f'{node.part}: {node.stage} 입고창고는 현장창고여야 합니다.')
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
                             child.part, '', '사용', quantity, child.unit, child.issue, '미사용', '', '메인', ''])
    pending = sum(r.get('decision', '미검토') == '미검토' for r in project.review)
    if pending:
        warnings.append(f'참고/최종 구성 차이 미검토 {pending}건: 검토 목록에서 확인하세요.')
    errors.extend(item_upload_rows(project, db)[1])
    return route_rows, bom_rows, list(dict.fromkeys(errors)), list(dict.fromkeys(warnings))


BACKUP_SCHEMA = '''CREATE TABLE IF NOT EXISTS mes_bom_draft_backups (
    id INTEGER PRIMARY KEY, saved_at TEXT NOT NULL, output_path TEXT NOT NULL,
    source_file TEXT NOT NULL, reference_part TEXT NOT NULL, project_json TEXT NOT NULL,
    routes_json TEXT NOT NULL, bom_json TEXT NOT NULL, xlsx_blob BLOB NOT NULL,
    sha256 TEXT NOT NULL, status TEXT NOT NULL, items_json TEXT NOT NULL DEFAULT '[]')'''
EXCLUSION_SCHEMA = '''CREATE TABLE IF NOT EXISTS mes_excluded_parts (
    part_code TEXT PRIMARY KEY CHECK(trim(part_code) <> ''),
    reason TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL)'''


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
        ensure_backup_schema(conn)
        return conn.execute('SELECT id,saved_at,output_path,reference_part,status FROM mes_bom_draft_backups ORDER BY id DESC').fetchall()


def ensure_backup_schema(conn):
    conn.execute(BACKUP_SCHEMA)
    if 'items_json' not in {r[1] for r in conn.execute('PRAGMA table_info(mes_bom_draft_backups)')}:
        conn.execute("ALTER TABLE mes_bom_draft_backups ADD COLUMN items_json TEXT NOT NULL DEFAULT '[]'")


def load_backup(db_path, backup_id):
    with backup_connection(db_path) as conn:
        row = conn.execute('SELECT project_json FROM mes_bom_draft_backups WHERE id=?', (backup_id,)).fetchone()
        if not row:
            raise ValueError('선택한 백업이 없습니다.')
        return Project.from_json(row[0])


def saved_exclusions(db_path):
    with backup_connection(db_path) as conn:
        conn.execute(EXCLUSION_SCHEMA)
        return conn.execute('SELECT part_code,reason FROM mes_excluded_parts ORDER BY part_code').fetchall()


def forget_exclusion(db_path, part):
    with backup_connection(db_path) as conn:
        conn.execute(EXCLUSION_SCHEMA)
        conn.execute('DELETE FROM mes_excluded_parts WHERE part_code=?', (part,))


def export_xlsx(project, db, output, backup_db=None, sheet_outputs=None, tables_override=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    if tables_override is None:
        routes, bom, errors, warnings = output_tables(project, db)
        items, item_errors = item_upload_rows(project, db)
        if sheet_outputs is not None and set(sheet_outputs) == {'품목정보'}:
            errors = item_errors
    else:
        routes, bom, items = tables_override
        errors, warnings = [], []
    items, reactivated = prepare_item_rows(items, db)
    if errors:
        raise ValueError('\n'.join(errors))
    if project.exclusions and backup_db is None:
        raise ValueError('기억한 제외 품번을 저장하려면 MES DB를 지정하세요.')
    target = Path(output).resolve()
    if target.suffix.lower() != '.xlsx':
        raise ValueError('xlsx 파일로 저장하세요.')
    if project.source and target == Path(project.source).resolve():
        raise ValueError('원본과 다른 파일로 저장하세요.')
    book = Workbook()
    book.remove(book.active)
    for title, headers, rows in [('경로유형정보', ROUTE_HEADERS, routes), ('BOM정보', BOM_HEADERS, bom),
                                 ('품목정보', ITEM_OUTPUT_HEADERS, items)]:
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
        if title == '품목정보':
            from openpyxl.comments import Comment
            status_column = ITEM_OUTPUT_HEADERS.index('사용유무') + 1
            for row_number, values in enumerate(items, 2):
                if values[0] in reactivated:
                    cell = ws.cell(row_number, status_column)
                    cell.fill = PatternFill('solid', fgColor='FFF2CC')
                    cell.font = Font(name='맑은 고딕', size=10, bold=True, color='9C0006')
                    cell.comment = Comment('미사용 → 사용으로 변경한 품목입니다. 품목정보 업로드 시 사용 상태가 전환됩니다.', 'MES BOM 편집기')
        for col in range(1, len(headers) + 1):
            width = max(len(str(ws.cell(r, col).value or '')) for r in range(1, min(ws.max_row, 200) + 1))
            ws.column_dimensions[get_column_letter(col)].width = min(48, max(16, width * 1.6))
        ws.row_dimensions[1].height = 32
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
    temp = target.with_name(target.stem + '.' + uuid.uuid4().hex + '.tmp.xlsx')
    backup_id = None
    split_temps = []
    try:
        book.save(temp)
        if sheet_outputs is not None:
            from openpyxl import load_workbook
            if not sheet_outputs or set(sheet_outputs) - set(book.sheetnames):
                raise ValueError('저장할 MES 정보 종류를 선택하세요.')
            for title, destination in sheet_outputs.items():
                destination = Path(destination).resolve()
                if project.source and destination == Path(project.source).resolve():
                    raise ValueError('원본과 다른 파일로 저장하세요.')
                staged = destination.with_name(destination.stem + '.' + uuid.uuid4().hex + '.tmp.xlsx')
                split_temps.append((staged, destination))
                single = load_workbook(temp)
                try:
                    for name in list(single.sheetnames):
                        if name != title:
                            single.remove(single[name])
                    single.save(staged)
                finally:
                    single.close()
        if backup_db is not None:
            if not Path(backup_db).is_file():
                raise ValueError('백업할 MES DB 파일이 없습니다.')
            payload = temp.read_bytes()
            with backup_connection(backup_db) as conn:
                ensure_backup_schema(conn)
                conn.execute(EXCLUSION_SCHEMA)
                conn.executemany('INSERT INTO mes_excluded_parts(part_code,reason,updated_at) VALUES(?,?,?) '
                                 'ON CONFLICT(part_code) DO UPDATE SET reason=excluded.reason,updated_at=excluded.updated_at',
                                 [(part, reason, datetime.now().astimezone().isoformat(timespec='seconds'))
                                  for part, reason in project.exclusions.items()])
                backup_id = conn.execute('INSERT INTO mes_bom_draft_backups(saved_at,output_path,source_file,reference_part,project_json,routes_json,bom_json,xlsx_blob,sha256,status,items_json) '
                                         'VALUES(?,?,?,?,?,?,?,?,?,?,?)',
                                         (datetime.now().astimezone().isoformat(timespec='seconds'), str(target), project.source, project.reference,
                                          project.to_json(), json.dumps(routes, ensure_ascii=False), json.dumps(bom, ensure_ascii=False), payload,
                                          hashlib.sha256(payload).hexdigest(), '파일 반영 대기', json.dumps(items, ensure_ascii=False))).lastrowid
        # DB 백업 성공 후에만 최종 파일을 교체한다.
        if sheet_outputs is None:
            temp.replace(target)
        else:
            for staged, destination in split_temps:
                staged.replace(destination)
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
        for staged, _ in split_temps:
            staged.unlink(missing_ok=True)
    return len(routes), len(bom), warnings
