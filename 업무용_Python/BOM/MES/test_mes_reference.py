
# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

import hashlib
import json
from pathlib import Path
import sqlite3
import tempfile
import unittest

from MESBomModel import (ACCESSORY, FINISH, MATERIAL, EXTERNAL_WAREHOUSES, Project,
                         build_project, output_tables, export_xlsx, list_backups, load_backup,
                         read_db, saved_exclusions, forget_exclusion)
from MESChangeSource import build_change_project, read_change_models
from test_mes_bom_builder import item
from openpyxl import Workbook


class ReferenceTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.folder = Path(self.tmp.name)
        self.db = {'items': {}, 'routes': [], 'bom': [], 'excluded': set()}
        for code, name in [('HA000010A', 'COOLING MODULE'), ('HA000020A', 'COOLING MODULE'),
                           ('IA000011A', 'RADIATOR ASSY'), ('IA000021A', 'RADIATOR ASSY'),
                           ('AB000001A', '공통품목'), ('AB000002A', '참고에만있음'), ('AB000003A', '최종에만있음'),
                           ('AB000004A', 'ACCESSORY SET'), ('AB000005A', '악세사리 자재')]:
            self.db['items'][code] = {'part_name': name, 'use_status': '사용', 'issue_warehouse': '', 'receipt_warehouse': '', 'raw_json': '{}'}
        for parent, child, qty, route in [('HA000010A', 'IA000011A', '1', '완성조립'),
                                          ('IA000011A', 'AB000001A', '2', '용접>Leak Test'),
                                          ('IA000011A', 'AB000002A', '9', '용접>Leak Test')]:
            self.db['bom'].append({'parent_code': parent, 'child_code': child, 'consumption_qty': qty,
                                   'route_name': route, 'issue_warehouse': '원자재창고'})

    def changelist(self):
        path = self.folder / 'change.xlsx'
        wb = Workbook()
        ws = wb.active
        ws.append(['Colling module', 'HA000010A', '', '', 'COOLING MODULE', 'HA000020A'])
        ws.append([])
        ws.append(['Level', 'Part Number', 'Quantity', 'Name', 'Level', 'Part Number', 'Quantity', 'Name'])
        ws.append([0, 'HA000010A', 1, 'COOLING MODULE', 0, 'HA000020A', 1, 'COOLING MODULE'])
        ws.append([1, 'IA000011A', 1, 'RADIATOR ASSY', 1, 'IA000021A', 2, 'RADIATOR ASSY'])
        ws.append([2, 'AB000001A', 2, '공통품목', 2, 'AB000001A', 3, '공통품목'])
        ws.append([2, 'AB000002A', 9, '참고에만있음', 2, 'AB000003A', 4, '최종에만있음'])
        # 이 행은 원품번 대응이 아니라 추가 품목이므로 왼쪽을 비운다.
        ws.cell(7, 2, None)
        ws.cell(7, 2).value = None
        wb.save(path)
        wb.close()
        return path

    def test_reference_left_and_final_right_are_separated(self):
        path = self.changelist()
        reference, final, names, replacements = read_change_models(path)
        self.assertEqual(reference, 'HA000010A')
        self.assertEqual(final[0].part_number, 'HA000020A')
        self.assertEqual(final[-1].quantity, 4)
        self.assertEqual(replacements['IA000011A'], {'IA000021A'})

    def test_unmarked_comparison_with_extra_leading_description_keeps_final_column(self):
        from openpyxl import load_workbook
        path = self.changelist()
        _, before, _, mapping = read_change_models(path)
        wb = load_workbook(path)
        ws = wb.active
        ws.insert_cols(2)
        ws.cell(3, 2, '비고')
        wb.save(path)
        wb.close()
        _, after, _, replacements = read_change_models(path)
        self.assertEqual([(i.path, i.quantity) for i in after], [(i.path, i.quantity) for i in before])
        self.assertEqual(replacements, mapping)

    def action_list(self):
        path = self.folder / 'action.xlsx'
        wb = Workbook()
        ws = wb.active
        ws.append(['', 'Colling module', 'HA000010A', '', '', '', 'COOLING MODULE', 'HA000020A'])
        ws.append(['구분', 'Level', 'Part Number', 'Quantity', 'Name', 'Level', 'Part Number', 'Quantity', 'Name'])
        ws.append(['C', 0, 'HA000010A', 1, 'COOLING MODULE', 0, 'HA000020A', 1, 'COOLING MODULE'])
        ws.append(['C', 1, 'IA000011A', 1, 'RADIATOR ASSY', 1, 'IA000021A', 2, 'RADIATOR ASSY'])
        ws.append(['', 2, 'AB000001A', 5, '공통품목', '', '', '', ''])
        ws.append(['D', 2, 'AB000002A', 9, '삭제품목', '', '', '', ''])
        ws.append(['A', '', '', '', '', 2, 'AB000003A', 4, '추가품목'])
        wb.save(path)
        wb.close()
        return path

    def test_actions_keep_unchanged_old_part_and_its_quantity(self):
        reference, items, names, mapping = read_change_models(self.action_list())
        self.assertEqual([i.part_number for i in items], ['HA000020A', 'IA000021A', 'AB000001A', 'AB000003A'])
        self.assertEqual(items[2].quantity, 5)
        self.assertEqual(items[2].path, 'HA000020A > IA000021A > AB000001A')
        self.assertEqual(mapping['IA000011A'], {'IA000021A'})

    def test_initial_n_column_preserves_erp_and_mes_actions(self):
        from openpyxl import load_workbook
        from ChangeListParser import parse_change_list
        from ERPComparatorChangeList import collect_changed_paths, build_bom_upload_rows
        from dataclasses import asdict
        # N 열의 위치와 헤더 유무가 달라도 기존 A/D/C 및 무표시 행을 유지한다.
        for position, title in [(1, '초도품'), (2, 'N'), (1, '')]:
            with self.subTest(position=position, title=title):
                path = self.action_list()
                erp_before = [asdict(i) for i in parse_change_list(path)]
                changed_before = collect_changed_paths(path)
                rows_before = build_bom_upload_rows(parse_change_list(path), changed_before)
                _, before, _, mapping = read_change_models(path)
                expected = [(i.path, i.quantity) for i in before]
                wb = load_workbook(path)
                ws = wb.active
                ws.insert_cols(position)
                ws.cell(2, position, title)
                for row in range(3, 8):
                    ws.cell(row, position, 'N')
                wb.save(path)
                wb.close()
                self.assertEqual([asdict(i) for i in parse_change_list(path)], erp_before)
                self.assertEqual(collect_changed_paths(path), changed_before)
                self.assertEqual(build_bom_upload_rows(parse_change_list(path), collect_changed_paths(path)), rows_before)
                _, after, _, replacements = read_change_models(path)
                self.assertEqual([(i.path, i.quantity) for i in after], expected)
                self.assertEqual(replacements, mapping)
                project = build_change_project(path, self.db)
                self.assertNotIn('AB000002A', [n.part for n in project.nodes])
                self.assertIn('AB000003A', [n.part for n in project.nodes])

    def test_deleted_reference_items_do_not_remain_active_or_unreviewed(self):
        project = build_change_project(self.action_list(), self.db)
        self.assertNotIn('AB000002A', [n.part for n in project.nodes])
        self.assertIn('AB000001A', [n.part for n in project.nodes])
        self.assertFalse(any(r['node']['part'] == 'AB000001A' for r in project.review))
        deleted = next(r for r in project.review if r['node']['part'] == 'AB000002A')
        self.assertEqual(deleted['decision'], '삭제(D)')
        self.assertEqual(float(next(n.quantity for n in project.nodes if n.part == 'AB000001A')), 5)
        added = next(n for n in project.nodes if n.part == 'AB000003A')
        self.assertEqual(project.get(added.parent).part, 'IA000021A')
        self.assertEqual(float(added.quantity), 4)
        self.assertFalse(any(r['node']['part'] == added.part for r in project.review))

    def test_explicit_add_does_not_require_item_master(self):
        del self.db['items']['AB000003A']
        project = build_change_project(self.action_list(), self.db)
        added = next(n for n in project.nodes if n.part == 'AB000003A')
        self.assertEqual(project.get(added.parent).part, 'IA000021A')
        self.assertEqual(float(added.quantity), 4)

    def tank_regrouping_list(self):
        path = self.folder / 'tank_regrouping.xlsx'
        wb = Workbook()
        ws = wb.active
        ws.append(['', 'Colling module', 'HA000010A', '', '', '', 'COOLING MODULE', 'HA000020A'])
        ws.append(['구분', 'Level', 'Part Number', 'Quantity', 'Name', 'Level', 'Part Number', 'Quantity', 'Name'])
        ws.append(['C', 0, 'HA000010A', 1, 'COOLING MODULE', 0, 'HA000020A', 1, 'COOLING MODULE'])
        ws.append(['', 1, 'IA000011A', 1, 'RADIATOR ASSY'])
        ws.append(['D', 2, 'AB000002A', 9, 'OLD PART'])
        ws.append(['A', '', '', '', '', 2, 'IA000099A', 2, "TANK ASS'Y"])
        ws.append(['A', '', '', '', '', 3, 'AB000002A', 3, 'RELOCATED PART'])
        ws.append(['A', '', '', '', '', 3, 'AB000003A', 4, 'NEW PART'])
        wb.save(path)
        wb.close()
        return path

    def test_added_tank_design_assy_flattens_even_with_stored_route(self):
        self.db['items']['IA000099A'] = dict(part_name="TANK ASS'Y", use_status='사용')
        self.db['routes'].append(dict(parent_code='IA000099A', route_type='대표경로',
                                      route_code='용접>Leak Test', use_status='사용', receipt_warehouse='현장창고'))
        project = build_change_project(self.tank_regrouping_list(), self.db)
        by_part = {n.part: n for n in project.nodes}
        self.assertNotIn('IA000099A', by_part)
        tank = by_part['IA000011A']
        self.assertFalse(tank.reuse_existing)
        for part, qty in [('AB000002A', 3), ('AB000003A', 4)]:
            self.assertEqual(by_part[part].parent, tank.id)
            self.assertEqual(float(by_part[part].quantity), qty)
            self.assertFalse(any(r['node']['part'] == part and r['decision'] == '미검토' for r in project.review))
        self.assertTrue(any(r['node']['part'] == 'AB000002A' and r['decision'] == '삭제(D)' for r in project.review))
        rows = [r for r in output_tables(project, self.db)[1] if r[0] == tank.part]
        self.assertEqual({r[6]: r[9] for r in rows}, {'AB000001A': 2, 'AB000002A': 3, 'AB000003A': 4})

    def test_explicit_add_with_missing_parent_stays_in_review(self):
        path = self.action_list()
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb.active.cell(4, 7, 'IA000099A')
        wb.active.cell(4, 3, 'IA000098A')
        wb.save(path)
        wb.close()
        self.db['items']['IA000099A'] = dict(self.db['items']['IA000021A'])
        project = build_change_project(path, self.db)
        self.assertNotIn('AB000003A', [n.part for n in project.nodes])
        self.assertTrue(any(r['node']['part'] == 'AB000003A' for r in project.review))

    def test_regrouped_tank_children_without_master_or_with_inactive_design_parent(self):
        path = self.tank_regrouping_list()
        for status in (None, '미사용'):
            with self.subTest(status=status):
                if status:
                    self.db['items']['IA000099A'] = dict(part_name="TANK ASS'Y", use_status=status)
                    self.db['routes'] = [dict(parent_code='IA000099A', route_type='대표경로',
                                             route_code='용접>Leak Test', use_status='사용')]
                project = build_change_project(path, self.db)
                self.assertNotIn('IA000099A', [n.part for n in project.nodes])
                tank = next(n for n in project.nodes if n.part == 'IA000011A')
                self.assertEqual({n.part: float(n.quantity) for n in project.children(tank.id)},
                                 {'AB000001A': 2, 'AB000002A': 3, 'AB000003A': 4})

    def test_regrouping_keeps_inactive_child_filtered(self):
        self.db['items']['AB000003A']['use_status'] = '미사용'
        project = build_change_project(self.tank_regrouping_list(), self.db)
        self.assertNotIn('AB000003A', [n.part for n in project.nodes])
        self.assertIn('AB000002A', [n.part for n in project.nodes])

    def test_unchanged_row_ignores_after_cells_and_deleted_parent_subtree(self):
        path = self.action_list()
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb.active
        ws.cell(5, 7, 'SHOULD_NOT_BE_USED')
        ws.cell(5, 8, 999)
        ws.cell(4, 1, 'D')
        wb.save(path)
        wb.close()
        parsed = read_change_models(path)[1]
        self.assertEqual([i.part_number for i in parsed], ['HA000020A'])

    def test_changed_row_without_after_part_reports_source_row(self):
        path = self.action_list()
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb.active.cell(4, 7).value = None
        wb.active.cell(4, 8).value = None
        wb.save(path)
        wb.close()
        with self.assertRaisesRegex(ValueError, '4행.*C'):
            read_change_models(path)

    def test_quantity_only_change_reuses_same_shared_rule_as_erp(self):
        path = self.action_list()
        from openpyxl import load_workbook
        from ChangeListParser import parse_change_list, resolve_change_part_number
        wb = load_workbook(path)
        wb.active.cell(4, 7).value = None
        wb.active.cell(4, 8, 7)
        wb.save(path)
        wb.close()
        erp_items = parse_change_list(path)
        mes_items = read_change_models(path)[1]
        self.assertEqual(next(i.quantity for i in erp_items if i.part_number == 'IA000011A'), 7)
        self.assertEqual(next(i.quantity for i in mes_items if i.part_number == 'IA000011A'), 7)
        project = build_change_project(path, self.db)
        tank = next(n for n in project.nodes if n.part == 'IA000011A')
        self.assertFalse(tank.reuse_existing)
        self.assertEqual(float(tank.quantity), 7)
        self.assertEqual(resolve_change_part_number('IA000011A', '', 0), 'IA000011A')
        self.assertEqual(resolve_change_part_number('IA000011A', '', None), '')

    def test_add_without_new_part_does_not_reuse_old_part(self):
        path = self.action_list()
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb.active.cell(7, 3, 'AB000002A')
        wb.active.cell(7, 7).value = None
        wb.save(path)
        wb.close()
        with self.assertRaisesRegex(ValueError, '7행.*A'):
            read_change_models(path)

    def reuse_list(self, core_action='', tank_action='C'):
        for part in ('IA000030A', 'IA000031A'):
            self.db['items'][part] = {'part_name': 'CORE ASSY', 'use_status': '사용', 'issue_warehouse': '현장창고', 'raw_json': '{}'}
        self.db['bom'] = [
            {'parent_code': p, 'child_code': c, 'consumption_qty': q, 'route_name': route, 'issue_warehouse': '원자재창고'}
            for p, c, q, route in [('HA000010A', 'IA000011A', '1', '완성조립'),
                                   ('IA000011A', 'IA000030A', '2', '용접>Leak Test'),
                                   ('IA000030A', 'AB000005A', '4', 'CORE조립>BRAZING')]]
        path = self.folder / 'reuse.xlsx'
        wb = Workbook()
        ws = wb.active
        ws.append(['', 'Colling module', 'HA000010A', '', '', '', 'COOLING MODULE', 'HA000020A'])
        ws.append(['구분', 'Level', 'Part Number', 'Quantity', 'Name', 'Level', 'Part Number', 'Quantity', 'Name'])
        ws.append(['C', 0, 'HA000010A', 1, 'COOLING MODULE', 0, 'HA000020A', 1, 'COOLING MODULE'])
        ws.append([tank_action, 1, 'IA000011A', 1, 'RADIATOR ASSY', 1, 'IA000021A' if tank_action else '', 1, 'RADIATOR ASSY'])
        ws.append([core_action, 2, 'IA000030A', 2, 'CORE ASSY', 2, 'IA000031A' if core_action else '', 2, 'CORE ASSY'])
        ws.append(['', 3, 'AB000005A', 3, '자재', '', '', '', ''])
        wb.save(path)
        wb.close()
        return path

    def test_unchanged_core_is_link_only_and_not_exported_as_parent(self):
        project = build_change_project(self.reuse_list(), self.db)
        core = next(n for n in project.nodes if n.part == 'IA000030A')
        self.assertTrue(core.reuse_existing)
        self.assertEqual(project.children(core.id), [])
        self.assertNotIn('AB000005A', [n.part for n in project.nodes])
        routes, bom, errors, _ = output_tables(project, self.db)
        self.assertEqual(errors, [])
        self.assertEqual({r[0] for r in routes}, {'HA000020A', 'IA000021A'})
        self.assertTrue(any(r[0] == 'IA000021A' and r[6] == 'IA000030A' and r[9] == 2 for r in bom))
        self.assertFalse(any(r[0] == 'IA000030A' or r[6] == 'AB000005A' for r in bom))
        self.assertTrue(Project.from_json(project.to_json()).get(core.id).reuse_existing)

    def test_changed_core_still_expands_and_exports(self):
        project = build_change_project(self.reuse_list(core_action='C'), self.db)
        core = next(n for n in project.nodes if n.part == 'IA000031A')
        self.assertFalse(core.reuse_existing)
        self.assertTrue(project.children(core.id))
        routes, bom, errors, _ = output_tables(project, self.db)
        self.assertEqual(errors, [])
        self.assertIn('IA000031A', {r[0] for r in routes})
        self.assertTrue(any(r[0] == 'IA000031A' and r[6] == 'AB000005A' and r[9] == 3 for r in bom))

    def test_unchanged_root_does_not_hide_changed_tank_and_core(self):
        path = self.reuse_list(core_action='C')
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb.active
        ws.cell(1, 8, 'HA000010A')
        ws.cell(3, 1).value = None
        ws.cell(3, 7).value = None
        wb.save(path)
        wb.close()
        project = build_change_project(path, self.db)
        by_part = {n.part: n for n in project.nodes}
        self.assertIn('IA000021A', by_part)
        self.assertIn('IA000031A', by_part)
        self.assertFalse(by_part['HA000010A'].reuse_existing)
        self.assertEqual(output_tables(project, self.db)[2], [])

    def test_header_product_ids_and_inactive_intermediate_assy(self):
        path = self.folder / 'metadata_change.xlsx'
        wb = Workbook()
        ws = wb.active
        ws.cell(3, 4, 'HA000010A/3(MODEL)')
        ws.cell(3, 8, 'HA000020A/0(OPTION)')
        ws.cell(3, 12, 'HA000020A/1(OPTION)')
        headers = ['', 'Level', 'Part Name', 'ID(Part Number)', 'Rev', 'Remark', "Q'ty",
                   'ID(Part Number)', 'Rev', 'Remark', "Q'ty", 'ID(Part Number)', 'Rev', 'Remark', "Q'ty"]
        for col, value in enumerate(headers, 1):
            ws.cell(4, col, value)
        rows = [(1, 'AB000009A', 'RAD+CAC SUB ASSY'),
                (2, 'IA000011A', 'RADIATOR ASSY'), (3, 'IA000030A', 'CORE ASSY'),
                (4, 'AB000001A', 'BRACKET')]
        for row, (level, part, name) in enumerate(rows, 5):
            ws.cell(row, 2, level)
            ws.cell(row, 3, name)
            ws.cell(row, 4, part)
            ws.cell(row, 7, 1)
        wb.save(path)
        wb.close()
        self.db['items']['AB000009A'] = dict(part_name='RAD+CAC SUB ASSY', use_status='미사용')
        self.db['items']['IA000011A']['part_name'] = 'THERMAL (RADIATOR)'
        self.db['items']['IA000030A'] = dict(part_name='CORE ASSY', use_status='사용', raw_json='{}')
        self.db['bom'] = [dict(parent_code=p, child_code=c, consumption_qty='1', route_name=route, issue_warehouse='원자재창고')
                          for p, c, route in [('HA000010A', 'IA000011A', '완성조립'),
                                              ('IA000011A', 'IA000030A', 'CLINCHING'),
                                              ('IA000030A', 'AB000001A', 'CORE조립>BRAZING')]]
        self.db['routes'] = [dict(parent_code='IA000011A', route_type='대표경로', route_code='CLINCHING',
                                  use_status='사용', receipt_warehouse='현장창고')]
        reference, items, names, _ = read_change_models(path)
        self.assertEqual(reference, 'HA000010A')
        self.assertEqual(items[0].part_number, 'HA000020A')
        final = build_project(items, self.db, names)
        self.assertIn('IA000030A', [n.part for n in final.nodes])
        project = build_change_project(path, self.db)
        tank = next(n for n in project.nodes if n.part == 'IA000011A')
        self.assertEqual(tank.stage, 'TANK')
        self.assertEqual(tank.route, 'CLINCHING')
        self.assertTrue(tank.reuse_existing)
        self.assertNotIn('AB000009A', [n.part for n in project.nodes])
        self.assertEqual(output_tables(project, self.db)[2], [])

    def test_unchanged_tank_does_not_hide_changed_core(self):
        project = build_change_project(self.reuse_list(tank_action='', core_action='C'), self.db)
        by_part = {n.part: n for n in project.nodes}
        self.assertIn('IA000031A', by_part)
        self.assertFalse(by_part['IA000011A'].reuse_existing)
        self.assertEqual(output_tables(project, self.db)[2], [])

    def test_changed_review_entries_are_not_silently_discarded_by_root_reuse(self):
        path = self.reuse_list(core_action='C')
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb.active.cell(1, 8, 'HA000010A')
        wb.active.cell(3, 1).value = None
        wb.active.cell(3, 7).value = None
        wb.save(path)
        wb.close()
        self.db['bom'] = self.db['bom'][:1]
        project = build_change_project(path, self.db)
        review_parts = {r['node']['part'] for r in project.review}
        self.assertIn('IA000031A', review_parts)
        self.assertFalse(project.primary_root().reuse_existing)

    def test_unchanged_tank_stops_entire_subtree(self):
        project = build_change_project(self.reuse_list(tank_action=''), self.db)
        self.assertEqual({n.part for n in project.nodes}, {'HA000020A', 'IA000011A'})
        routes, bom, errors, _ = output_tables(project, self.db)
        self.assertEqual(errors, [])
        self.assertEqual([r[0] for r in routes], ['HA000020A'])
        self.assertEqual([(r[0], r[6]) for r in bom], [('HA000020A', 'IA000011A')])

    def test_reused_parent_missing_database_bom_is_reported(self):
        project = build_change_project(self.reuse_list(), self.db)
        self.db['bom'] = [r for r in self.db['bom'] if r['parent_code'] != 'IA000030A']
        self.assertTrue(any('IA000030A: 기존 DB BOM이 없습니다' in e for e in output_tables(project, self.db)[2]))
        core = next(n for n in project.nodes if n.part == 'IA000030A')
        tank = next(n for n in project.nodes if n.part == 'IA000021A')
        with self.assertRaisesRegex(ValueError, '기존 DB BOM 유지'):
            project.move(tank.id, core.id)

    def test_copy_db_and_present_final_only_and_reference_only_for_review(self):
        project = build_change_project(self.changelist(), self.db)
        self.assertEqual(project.reference, 'HA000010A')
        codes = {n.part for n in project.nodes}
        self.assertIn('HA000020A', codes)
        self.assertIn('IA000021A', codes)
        self.assertNotIn('HA000010A', codes)
        self.assertNotIn('AB000003A', codes)
        self.assertIn('AB000002A', codes)
        self.assertEqual(len(project.review), 2)
        common = next(n for n in project.nodes if n.part == 'AB000001A')
        self.assertEqual(float(common.quantity), 3)
        tank = next(n for n in project.nodes if n.part == 'IA000021A')
        added = next(r for r in project.review if r['node']['part'] == 'AB000003A')
        project.resolve_review(added['id'], tank.id)
        self.assertEqual(float(next(n for n in project.nodes if n.part == 'AB000003A').quantity), 4)
        obsolete = next(r for r in project.review if r['node']['part'] == 'AB000002A')
        project.resolve_review(obsolete['id'], exclude=True)
        self.assertNotIn('AB000002A', [n.part for n in project.nodes])
        self.assertEqual(Project.from_json(project.to_json()).reference, 'HA000010A')

    def accessory(self):
        return build_project([item('HA000020A'), item('HA000020A > AB000004A', 2),
                              item('HA000020A > AB000004A > AB000005A', 3)], self.db)

    def test_changed_reference_material_to_accessory_becomes_separate_root(self):
        path = self.action_list()
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb.active
        ws.cell(5, 1, 'C')
        ws.cell(5, 7, 'AB000004A')
        ws.cell(5, 8, 2)
        ws.cell(5, 9, 'ACCESSORY SET')
        ws.insert_rows(6)
        for col, value in enumerate(['A', '', '', '', '', 3, 'AB000005A', 3, 'ACCESSORY PART'], 1):
            ws.cell(6, col, value)
        wb.save(path)
        wb.close()
        project = build_change_project(path, self.db)
        accessory = next(n for n in project.nodes if n.part == 'AB000004A')
        self.assertEqual(accessory.stage, ACCESSORY)
        self.assertIsNone(accessory.parent)
        self.assertEqual(accessory.route, ACCESSORY)
        self.assertEqual(accessory.receipt, '현장창고')
        child = next(n for n in project.nodes if n.part == 'AB000005A')
        self.assertEqual(child.parent, accessory.id)
        self.assertEqual(float(child.quantity), 3)
        self.assertFalse(any(r[6] == accessory.part for r in output_tables(project, self.db)[1]))

    def test_review_accessory_is_separate_even_when_finish_selected(self):
        project = self.accessory()
        accessory = next(n for n in project.nodes if n.stage == ACCESSORY)
        from dataclasses import asdict
        record = asdict(accessory)
        project.delete(accessory.id)
        project.review.append(dict(id='accessory-review', node=record, active_id=None, decision='미검토'))
        project.resolve_review('accessory-review', project.primary_root().id)
        restored = next(n for n in project.nodes if n.stage == ACCESSORY)
        self.assertIsNone(restored.parent)

    def test_accessory_detached_and_movable_without_quantity_expansion(self):
        project = self.accessory()
        accessory = next(n for n in project.nodes if n.stage == ACCESSORY)
        root = next(n for n in project.nodes if n.stage == FINISH)
        child = next(n for n in project.nodes if n.part == 'AB000005A')
        self.assertIsNone(accessory.parent)
        self.assertEqual(child.parent, accessory.id)
        routes, bom, errors, _ = output_tables(project, self.db)
        self.assertEqual(errors, [])
        self.assertFalse(any(r[6] == accessory.part for r in bom))
        self.assertEqual(bom[0][9], 3)
        project.move(child.id, root.id)
        self.assertEqual(child.quantity, '3')
        project.move(accessory.id, root.id)
        self.assertTrue(any(r[6] == accessory.part and r[9] == 2 for r in output_tables(project, self.db)[1]))

    def test_warehouse_defaults_and_material_external_hint(self):
        self.db['items']['AB000005A']['part_name'] = 'MATERIAL, SIDE PLATE'
        project = self.accessory()
        material = next(n for n in project.nodes if n.part == 'AB000005A')
        self.assertEqual(material.issue, EXTERNAL_WAREHOUSES[0])
        self.assertTrue(all(n.receipt == ('현장창고' if n.stage == ACCESSORY else '출하창고') for n in project.nodes if n.stage != MATERIAL))
        self.db['items']['AB000005A']['issue_warehouse'] = '차세대 사외창고'
        self.assertEqual(next(n.issue for n in self.accessory().nodes if n.part == 'AB000005A'), '차세대 사외창고')

    def test_export_automatic_backup_contains_exact_workbook_and_restorable_project(self):
        db_path = self.folder / 'mes.db'
        sqlite3.connect(db_path).close()
        project = self.accessory()
        target = self.folder / 'upload.xlsx'
        export_xlsx(project, self.db, target, backup_db=db_path)
        backups = list_backups(db_path)
        self.assertEqual(len(backups), 1)
        self.assertEqual(backups[0][-1], '저장 완료')
        restored = load_backup(db_path, backups[0][0])
        self.assertEqual(restored.to_json(), project.to_json())
        conn = sqlite3.connect(db_path)
        try:
            payload, sha = conn.execute('SELECT xlsx_blob,sha256 FROM mes_bom_draft_backups').fetchone()
            self.assertEqual(payload, target.read_bytes())
            self.assertEqual(sha, hashlib.sha256(payload).hexdigest())
            self.assertEqual(conn.execute("SELECT COUNT(*) FROM sqlite_master WHERE name='mes_bom'").fetchone()[0], 0)
        finally:
            conn.close()

    def test_backup_failure_does_not_overwrite_existing_export(self):
        target = self.folder / 'existing.xlsx'
        target.write_bytes(b'previous file')
        with self.assertRaises(ValueError):
            export_xlsx(self.accessory(), self.db, target, backup_db=self.folder / 'missing.db')
        self.assertEqual(target.read_bytes(), b'previous file')

    def test_remember_deleted_part_on_export_and_filter_next_build(self):
        project = self.accessory()
        child = next(n for n in project.nodes if n.part == 'AB000005A')
        project.exclude(child.id)
        self.assertIn('AB000005A', project.exclusions)
        db_path = self.folder / 'mes.db'
        conn = sqlite3.connect(db_path)
        conn.execute('CREATE TABLE mes_bom(parent_code TEXT,child_code TEXT)')
        conn.execute("INSERT INTO mes_bom VALUES('confirmed','AB000005A')")
        conn.commit()
        conn.close()
        self.assertEqual(saved_exclusions(db_path), [])
        export_xlsx(project, self.db, self.folder / 'saved.xlsx', backup_db=db_path)
        self.assertEqual(saved_exclusions(db_path)[0][0], 'AB000005A')
        conn = sqlite3.connect(db_path)
        try:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM mes_bom').fetchone()[0], 1)
        finally:
            conn.close()
        self.db['excluded'] = read_db(db_path)['excluded']
        # Accessory sets intentionally include globally excluded materials.
        self.assertIn('AB000005A', [n.part for n in self.accessory().nodes])
        forget_exclusion(db_path, 'AB000005A')
        self.db['excluded'] = read_db(db_path)['excluded']
        self.assertIn('AB000005A', [n.part for n in self.accessory().nodes])

    def test_remember_selected_parent_not_all_descendants(self):
        project = self.accessory()
        accessory = next(n for n in project.nodes if n.stage == ACCESSORY)
        project.exclude(accessory.id)
        self.assertEqual(set(project.exclusions), {'AB000004A'})
        self.assertNotIn('AB000005A', project.exclusions)
        self.assertEqual(len(project.nodes), 1)

    def test_temporary_delete_and_promotion_do_not_remember(self):
        project = self.accessory()
        accessory = next(n for n in project.nodes if n.stage == ACCESSORY)
        project.delete(accessory.id, promote=True)
        self.assertEqual(project.exclusions, {})
        self.assertEqual(len(project.nodes), 2)
        self.assertEqual(project.nodes[1].quantity, '3')

    def test_pending_memory_survives_draft_and_undo_snapshot_restores_it(self):
        project = self.accessory()
        before = project.to_json()
        project.exclude(project.nodes[2].id)
        restored = Project.from_json(project.to_json())
        self.assertIn('AB000005A', restored.exclusions)
        self.assertEqual(Project.from_json(before).exclusions, {})
        with self.assertRaisesRegex(ValueError, 'MES DB'):
            export_xlsx(project, self.db, self.folder / 'not_saved.xlsx')


if __name__ == '__main__':
    unittest.main()
