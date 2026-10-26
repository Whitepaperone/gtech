"""MES 취탈리스트의 왼쪽 참고 모델과 오른쪽 최종 리스트를 분리한다."""
from collections import defaultdict
from dataclasses import asdict
from decimal import Decimal
import re
from types import SimpleNamespace
import uuid

from MESBomModel import (FINISH, ISSUE_WAREHOUSES, build_project, configure_node, normalized_name, source_items)


def read_change_models(path, sheet=None):
    from openpyxl import load_workbook
    from ChangeListParser import (select_change_list_sheet, collect_header_columns, quantity_column_for_part,
                                  quantity_value, level_number, row_level, row_action, DELETE_ACTIONS,
                                  CHANGE_ACTIONS, ADD_ACTIONS, normalize_action)
    wb = load_workbook(path, data_only=True)
    try:
        ws, header = select_change_list_sheet(wb, sheet)
        columns = collect_header_columns(ws, header)
        parts = columns['part_number']
        if len(parts) < 2:
            return None
        first, last = parts[0], parts[-1]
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
        marker_layout = (1 not in columns['level'] or any(
            normalize_action(ws.cell(r, 1).value) in CHANGE_ACTIONS | ADD_ACTIONS | DELETE_ACTIONS
            for r in range(header + 1, ws.max_row + 1)))
        deleted_paths, deleted_depth = [], None
        left_stack = {0: reference} if reference else {}
        for r in range(header + 1, ws.max_row + 1):
            left = str(ws.cell(r, first).value or '').strip()
            after = str(ws.cell(r, last).value or '').strip()
            action = normalize_action(ws.cell(r, 1).value) if marker_layout else row_action(ws, r, columns)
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
                if not after:
                    raise ValueError(f'{r}행: {action} 행의 변경 후/추가 품번이 비어 있습니다.')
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
            entries.append((level, final, quantity))
            if left and final and (not marker_layout or action in CHANGE_ACTIONS):
                replacements[left].add(final)
        fallback, names = source_items(path, '취탈리스트', sheet)
        if not final_root:
            roots = [i.part_number for i in fallback if str(i.level) in ('0', '0.0')]
            final_root = roots[0] if len(roots) == 1 else ''
        if not final_root:
            raise ValueError('오른쪽 최종 완성품번을 찾지 못했습니다. 0레벨 또는 COOLING MODULE 옆 품번을 확인하세요.')
        stack[0] = final_root
        items = [SimpleNamespace(level='0', path=final_root, part_number=final_root, quantity=1, deleted_paths=deleted_paths)]
        for level, part, quantity in entries:
            if level == 0:
                continue
            for depth in list(stack):
                if depth >= level:
                    del stack[depth]
            item_path = ' > '.join([stack[d] for d in sorted(stack) if d < level] + [part])
            items.append(SimpleNamespace(level=str(level), path=item_path, part_number=part, quantity=quantity))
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
            project = build_project(baseline, db)
            project.reference = reference
            # D 행은 참고 DB를 복사해도 현재 구성에 남기지 않는다.
            deleted_paths = getattr(final_items[0], 'deleted_paths', [])
            for node in list(project.nodes):
                source_path = tuple(p.strip() for p in node.source_path.split('>'))
                if node.stage != FINISH and any(source_path[:len(p)] == p for p in deleted_paths):
                    project.review.append({'id': uuid.uuid4().hex, 'reason': '취탈리스트 D: 최종 구성에서 삭제',
                                           'node': asdict(node), 'active_id': None, 'decision': '삭제(D)'})
            removed_ids = {r['node']['id'] for r in project.review}
            project.nodes = [n for n in project.nodes if n.id not in removed_ids]
            target_root = next(n for n in final.nodes if n.stage == FINISH)
            qtys = defaultdict(set)
            for i in final_items:
                qtys[i.part_number].add(str(i.quantity))
            for node in project.nodes:
                old = node.part
                old_issue = node.issue
                if node.stage == FINISH:
                    node.part = target_root.part
                    node.name = target_root.name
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
                if node.stage == 'TANK':
                    from MESBomModel import TANK_WAREHOUSES
                    node.issue = TANK_WAREHOUSES[0]
            active_parts = {n.part for n in project.nodes}
            final_parts = {n.part for n in final.nodes}
            for node in project.nodes:
                if node.stage != FINISH and node.part not in final_parts:
                    node.notes += '; 참고 DB에만 있음: 유지/제외 확인 필요'
                    project.review.append({'id': uuid.uuid4().hex, 'reason': '참고 DB에만 있음 (현재 구성에 유지)',
                                           'node': asdict(node), 'active_id': node.id, 'decision': '미검토'})
            for node in final.nodes:
                if node.part not in active_parts:
                    project.review.append({'id': uuid.uuid4().hex, 'reason': '최종 리스트에만 있음 (추가 위치 선택)',
                                           'node': asdict(node), 'active_id': None, 'decision': '미검토'})
            project.omitted += final.omitted
    project.source, project.kind = str(path), '취탈리스트'
    return project
