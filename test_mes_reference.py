import hashlib
import json
from pathlib import Path
import sqlite3
import tempfile
import unittest

from MESBomModel import (ACCESSORY, FINISH, MATERIAL, EXTERNAL_WAREHOUSES, Project,
                         build_project, output_tables, export_xlsx, list_backups, load_backup)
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

    def test_deleted_reference_items_do_not_remain_active_or_unreviewed(self):
        project = build_change_project(self.action_list(), self.db)
        self.assertNotIn('AB000002A', [n.part for n in project.nodes])
        self.assertIn('AB000001A', [n.part for n in project.nodes])
        self.assertFalse(any(r['node']['part'] == 'AB000001A' for r in project.review))
        deleted = next(r for r in project.review if r['node']['part'] == 'AB000002A')
        self.assertEqual(deleted['decision'], '삭제(D)')
        self.assertEqual(float(next(n.quantity for n in project.nodes if n.part == 'AB000001A')), 5)
        self.assertTrue(any(r['node']['part'] == 'AB000003A' and r['decision'] == '미검토' for r in project.review))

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
        wb.save(path)
        wb.close()
        with self.assertRaisesRegex(ValueError, '4행.*C'):
            read_change_models(path)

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
        self.assertTrue(all(n.receipt == '출하창고' for n in project.nodes if n.stage != MATERIAL))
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


if __name__ == '__main__':
    unittest.main()
