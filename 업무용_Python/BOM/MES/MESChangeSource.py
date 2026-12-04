"""MES 취탈리스트의 왼쪽 참고 모델과 오른쪽 최종 리스트를 분리한다."""

# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

from collections import defaultdict
from dataclasses import asdict, replace
from decimal import Decimal
import re
from types import SimpleNamespace
import uuid

from MESBomModel import (ACCESSORY, FINISH, MATERIAL, ISSUE_WAREHOUSES, build_project, configure_node, normalized_name, source_items)


def read_change_models(path, sheet=None):
    from openpyxl import load_workbook
    from ChangeListParser import (select_change_list_sheet, collect_header_columns, quantity_column_for_part,
                                  quantity_value, level_number, row_level, row_action, DELETE_ACTIONS,
                                  CHANGE_ACTIONS, ADD_ACTIONS, action_columns, normalize_action, resolve_change_part_number)
    wb = load_workbook(path, data_only=True)
    try:
        ws, header = select_change_list_sheet(wb, sheet)
        columns = collect_header_columns(ws, header)
        parts = columns['part_number']
        if len(parts) < 2:
            return None
        first, last = parts[0], parts[-1]
        remark_columns = [cell.column for cell in ws[header]
                          if normalized_name(cell.value) in ('REMARK', 'REMARKS', 'REAMARK', '비고', '규격')]
        def remark_for(row, part_col):
            stop = next((p for p in parts if p > part_col), ws.max_column + 1)
            candidates = [c for c in remark_columns if part_col < c < stop]
            return str(ws.cell(row, candidates[0]).value or '').strip() if candidates else ''
        def code(value):
            match = re.search(r'(?:S-)?(?:[A-Z]-|[A-Z]{2})[0-9]{6}[A-Z]?(?:-[A-Z0-9_]+)*', str(value or ''))
            return match.group(0) if match else ''
        def root_for(part_col, stop):
            # COOLING / COLLING MODULE 옆의 품번을 우선한다.
            for row in ws.iter_rows():
                for cell in row:
                    if cell.column >= stop:
                        break
                    if cell.column < part_col - 2:
                        continue
                    label = normalized_name(cell.value)
                    if 'COOLINGMODULE' in label or 'COLLINGMODULE' in label:
                        nearby = sorted((c for c in row if part_col - 2 <= c.column < stop and c.column != cell.column),
                                        key=lambda c: abs(c.column - cell.column))
                        for candidate in nearby:
                            value = code(candidate.value)
                            if value:
                                return value
            # Some change lists put only product IDs (with drawing revisions)
            # above each Part Number header, without a COOLING MODULE label.
            for r in range(header - 1, 0, -1):
                value = code(ws.cell(r, part_col).value)
                if value:
                    return value
            for r in range(header + 1, ws.max_row + 1):
                if level_number(row_level(ws, r, columns)) == 0:
                    value = code(ws.cell(r, part_col).value)
                    if value:
                        return value
            return ''
        reference = root_for(first, parts[1])
        final_root = root_for(last, ws.max_column + 1)
        entries, replacements = [], defaultdict(set)
        stack = {}
        qtycol = quantity_column_for_part(last, None, columns['quantity'], len(parts) - 1)
        left_qtycol = quantity_column_for_part(first, parts[1], columns['quantity'], 0)
        marker_columns = action_columns(columns)
        marker_layout = (1 not in columns['level'] or any(
            row_action(ws, r, columns) or any(normalize_action(ws.cell(r, c).value) == 'N'
                                             for c in marker_columns)
            for r in range(header + 1, ws.max_row + 1)))
        deleted_paths, deleted_depth = [], None
        left_stack = {0: reference} if reference else {}
        for r in range(header + 1, ws.max_row + 1):
            left = str(ws.cell(r, first).value or '').strip()
            after = str(ws.cell(r, last).value or '').strip()
            action = row_action(ws, r, columns)
            level = level_number(row_level(ws, r, columns))
            if level is None:
                continue
            for depth in list(left_stack):
                if depth >= level:
                    del left_stack[depth]
            old_path = tuple([left_stack[d] for d in sorted(left_stack) if d < level] + ([left] if left else []))
            if left:
                left_stack[level] = left
            if deleted_depth is not None:
                if level > deleted_depth:
                    continue
                deleted_depth = None
            if action in DELETE_ACTIONS:
                if level == 0:
                    raise ValueError(f'{r}행: 완성품 0레벨을 삭제한 자료로는 최종 BOM을 만들 수 없습니다.')
                if left:
                    deleted_paths.append(old_path)
                deleted_depth = level
                continue
            if marker_layout and action in CHANGE_ACTIONS | ADD_ACTIONS:
                if action in CHANGE_ACTIONS:
                    previous = next((str(ws.cell(r, c).value).strip() for c in reversed(parts[:-1])
                                     if ws.cell(r, c).value is not None and str(ws.cell(r, c).value).strip()), '')
                    after = resolve_change_part_number(previous, after, ws.cell(r, qtycol).value if qtycol else None)
                if not after:
                    raise ValueError(f'{r}행: {action} 행의 변경 후/추가 품번이 비어 있습니다. '
                                     '동일 품번의 수량만 변경하는 C 행은 변경 후 수량을 입력하세요.')
                final, selected_qty = after, qtycol
            elif marker_layout:
                final, selected_qty = left, left_qtycol
            else:
                # 구분 열이 없는 단순 전/후 비교 양식도 기존처럼 지원한다.
                final, selected_qty = after or left, qtycol if after else left_qtycol
            if not final:
                continue
            if level == 0:
                final_root = final
            quantity = quantity_value(ws.cell(r, selected_qty).value) if selected_qty else 0
            selected_part = last if (marker_layout and action in CHANGE_ACTIONS | ADD_ACTIONS) or (not marker_layout and after) else first
            entries.append((level, final, quantity, action, remark_for(r, selected_part)))
            if left and final and (not marker_layout or action in CHANGE_ACTIONS):
                replacements[left].add(final)
        fallback, names = source_items(path, '취탈리스트', sheet)
        if not final_root:
            roots = [i.part_number for i in fallback if str(i.level) in ('0', '0.0')]
            final_root = roots[0] if len(roots) == 1 else ''
        if not final_root:
            raise ValueError('오른쪽 최종 완성품번을 찾지 못했습니다. 0레벨 또는 COOLING MODULE 옆 품번을 확인하세요.')
        stack[0] = final_root
        actions = defaultdict(set)
        for _, part, _, action, _ in entries:
            actions[part].add(action)
        if final_root != reference:
            actions[final_root].add('C')
        items = [SimpleNamespace(level='0', path=final_root, part_number=final_root, quantity=1, deleted_paths=deleted_paths,
                                 change_actions=dict(actions) if marker_layout else None)]
        for level, part, quantity, action, remark in entries:
            if level == 0:
                continue
            for depth in list(stack):
                if depth >= level:
                    del stack[depth]
            item_path = ' > '.join([stack[d] for d in sorted(stack) if d < level] + [part])
            items.append(SimpleNamespace(level=str(level), path=item_path, part_number=part, quantity=quantity,
                                         change_action=action, source_remark=remark))
            stack[level] = part
        return reference, items, names, replacements
    finally:
        wb.close()


def reference_items(db, root):
    by_parent = defaultdict(list)
    for row in db['bom']:
        by_parent[row['parent_code']].append(row)
    if root not in by_parent:
        return []
    result = [SimpleNamespace(level='0', path=root, part_number=root, quantity=1)]
    def visit(parent, path):
        routes = {r['route_code'] for r in db['routes'] if r['parent_code'] == parent and r['route_type'] == '대표경로' and r['use_status'] == '사용'}
        if len(routes) > 1:
            raise ValueError(f'{parent}: 참고 BOM 대표경로가 여러 개입니다.')
        rows = [r for r in by_parent[parent] if not routes or r['route_name'] in routes]
        children = {}
        for row in rows:
            part = row['child_code']
            qty = Decimal(str(row['consumption_qty']).replace(',', ''))
            children[part] = children.get(part, Decimal(0)) + qty
        for child, qty in children.items():
            if child in path:
                raise ValueError('참고 DB BOM에 순환 경로가 있습니다: ' + ' > '.join(path + [child]))
            child_path = path + [child]
            result.append(SimpleNamespace(level=str(len(path)), path=' > '.join(child_path), part_number=child, quantity=qty))
            visit(child, child_path)
    visit(root, [root])
    return result


def build_change_project(path, db, sheet=None):
    parsed = read_change_models(path, sheet)
    if parsed is None:
        items, names = source_items(path, '취탈리스트', sheet)
        project = build_project(items, db, names)
        project.omitted.append('취탈리스트 품번 열이 하나이므로 참고/최종 열 비교 없이 구성했습니다.')
    else:
        reference, final_items, names, replacements = parsed
        final = build_project(final_items, db, names)
        baseline = reference_items(db, reference) if reference else []
        if not baseline:
            project = final
            project.omitted.append(f'참고 모델 {reference or "미확인"}: DB BOM이 없어 최종 리스트로 구성했습니다.')
        else:
            project = build_project(baseline, db, names)
            project.reference = reference
            # D 행은 참고 DB를 복사해도 현재 구성에 남기지 않는다.
            deleted_paths = getattr(final_items[0], 'deleted_paths', [])
            for node in list(project.nodes):
                source_path = tuple(p.strip() for p in node.source_path.split('>'))
                if node.parent is not None and any(source_path[:len(p)] == p for p in deleted_paths):
                    project.review.append({'id': uuid.uuid4().hex, 'reason': '취탈리스트 D: 최종 구성에서 삭제',
                                           'node': asdict(node), 'active_id': None, 'decision': '삭제(D)'})
            removed_ids = {r['node']['id'] for r in project.review}
            project.nodes = [n for n in project.nodes if n.id not in removed_ids]
            target_root = final.primary_root()
            baseline_root = project.primary_root()
            qtys = defaultdict(set)
            for i in final_items:
                qtys[i.part_number].add(str(i.quantity))
            for node in project.nodes:
                old = node.part
                old_issue = node.issue
                if node.id == baseline_root.id:
                    node.part = target_root.part
                    node.name = target_root.name
                    node.stage = target_root.stage
                elif len(replacements.get(old, set())) == 1:
                    node.part = next(iter(replacements[old]))
                    node.name = db['items'].get(node.part, {}).get('part_name') or names.get(node.part, node.name)
                    if old != node.part:
                        node.notes += f'; 참고 {old} → 최종 {node.part} 변경 적용'
                if len(qtys.get(node.part, set())) == 1:
                    node.quantity = next(iter(qtys[node.part]))
                configure_node(node, db)
                if db['items'].get(node.part, {}).get('issue_warehouse', '') not in ISSUE_WAREHOUSES and old_issue in ISSUE_WAREHOUSES:
                    node.issue = old_issue
                if node.stage == 'TANK' and node.parent is not None:
                    from MESBomModel import TANK_WAREHOUSES
                    node.issue = TANK_WAREHOUSES[0]
            # 명시적인 A 행은 최종 구조의 부모를 찾을 수 있으면 바로 추가한다.
            # 품번만으로 부모가 여러 개 잡히는 경우에는 기존 검토 절차를 유지한다.
            added_paths = {i.path for i in final_items
                           if getattr(i, 'change_action', '') in {'A', 'ADD'}}
            mapped = {target_root.id: baseline_root}
            pending = list(final.nodes)
            while pending:
                progressed = False
                remaining = []
                for node in pending:
                    if node.id in mapped:
                        continue
                    parent = mapped.get(node.parent)
                    if node.parent is not None and parent is None:
                        remaining.append(node)
                        continue
                    candidates = [n for n in project.nodes if n.part == node.part
                                  and (parent is None or n.parent == parent.id)]
                    if len(candidates) == 1:
                        if node.stage == ACCESSORY:
                            project.make_accessory_root(candidates[0].id)
                        mapped[node.id] = candidates[0]
                        progressed = True
                    elif node.source_path in added_paths and (node.parent is None or parent is not None):
                        inserted = replace(node, id=uuid.uuid4().hex,
                                           parent=parent.id if parent else None)
                        inserted.notes += '; 취탈리스트 A: 자동 추가'
                        project.nodes.append(inserted)
                        mapped[node.id] = inserted
                        progressed = True
                    else:
                        remaining.append(node)
                if not progressed:
                    break
                pending = remaining
            active_parts = {n.part for n in project.nodes}
            final_parts = {n.part for n in final.nodes}
            for node in project.nodes:
                if node.parent is not None and node.part not in final_parts:
                    node.notes += '; 참고 DB에만 있음: 유지/제외 확인 필요'
                    project.review.append({'id': uuid.uuid4().hex, 'reason': '참고 DB에만 있음 (현재 구성에 유지)',
                                           'node': asdict(node), 'active_id': node.id, 'decision': '미검토'})
            for node in final.nodes:
                if node.part not in active_parts:
                    project.review.append({'id': uuid.uuid4().hex, 'reason': '최종 리스트에만 있음 (추가 위치 선택)',
                                           'node': asdict(node), 'active_id': None, 'decision': '미검토'})
            project.omitted += final.omitted
        project.side_plate_checks = final.side_plate_checks
        actions = getattr(final_items[0], 'change_actions', None)
        if actions is not None:
            apply_reuse_rules(project, actions)
    project.source, project.kind = str(path), '취탈리스트'
    project.source_sheet = sheet or ''
    return project


def apply_reuse_rules(project, actions):
    """구분 없는 기존 생산품은 링크만 유지하고 그 아래를 이번 업로드에서 제외한다."""
    changed = {'C', 'CHANGE', 'A', 'ADD'}
    changed_parts = {part for part, markers in actions.items() if set(markers) & changed}
    needed_parts = set(changed_parts)
    # Final-only assemblies live in the review list before the user inserts them.
    # Their unchanged ancestors must not erase those review entries either.
    for entry in project.review:
        node = entry['node']
        if node['part'] in changed_parts:
            needed_parts.update(p.strip() for p in node.get('source_path', '').split('>') if p.strip())
    for node in project.nodes:
        if node.part in needed_parts:
            parent = project.get(node.parent) if node.parent else None
            while parent:
                needed_parts.add(parent.part)
                parent = project.get(parent.parent) if parent.parent else None
    for node in project.nodes:
        if node.stage != MATERIAL:
            node.reuse_existing = node.part not in needed_parts
            if node.reuse_existing:
                node.notes = f'{node.notes}; 기존 DB BOM 유지: 경로/BOM 업로드 제외'.strip('; ')
                project.omitted.append(f'{node.part}: C/A 및 하위 변경 없음 · 기존 DB BOM 유지')
            elif node.part not in changed_parts:
                node.notes = f'{node.notes}; 하위 C/A 변경 반영: 상위 BOM 구성 유지'.strip('; ')
                project.omitted.append(f'{node.part}: 하위 C/A 변경이 있어 상위 구성을 유지했습니다.')
    reused_parts = {n.part for n in project.nodes if n.reuse_existing}
    for entry in project.review:
        node = entry['node']
        if node['stage'] != MATERIAL:
            node['reuse_existing'] = node['part'] not in needed_parts
            if node['reuse_existing']:
                reused_parts.add(node['part'])
    removed = set()
    while True:
        descendants = {n.id for n in project.nodes if n.parent in removed or
                       any(p.id == n.parent and p.reuse_existing for p in project.nodes)}
        if descendants <= removed:
            break
        removed |= descendants
    project.nodes = [n for n in project.nodes if n.id not in removed]
    project.review = [r for r in project.review if r.get('active_id') not in removed and not any(
        part in [p.strip() for p in r['node']['source_path'].split('>')][:-1] for part in reused_parts)]
    if removed:
        project.omitted.append(f'기존 DB BOM 유지 모품번의 하위 {len(removed)}건은 이번 구성에서 제외했습니다.')
