from __future__ import annotations

from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest

from MESBomModel import (FINISH, TANK, CORE, MATERIAL, ROUTES, TANK_WAREHOUSES,
                         Project, build_project, export_xlsx, output_tables, source_items)
from openpyxl import Workbook, load_workbook


def item(path, qty=1):
    return SimpleNamespace(path=path, part_number=path.split('>')[-1].strip(),
                           level=str(len(path.split('>')) - 1), quantity=qty)


class MESBuilderTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.folder = Path(self.tmp.name)
        self.db = {'items': {}, 'routes': [], 'bom': [], 'excluded': set()}
        for part, name in [('HA000001A', 'COOLING MODULE'), ('IA000002A', "RADIATOR ASS'Y"),
                           ('IA000003A', "CORE ASS'Y"), ('IC000004A', 'CORE ASSY'),
                           ('AB000005A', 'BRACKET ASSY'), ('AB000006A', '제관'), ('J-000007A', '소재')]:
            self.db['items'][part] = {'part_code': part, 'part_name': name, 'use_status': '사용',
                                     'receipt_warehouse': '입고창고', 'issue_warehouse': '자재창고', 'raw_json': '{}'}
        self.items = [item('HA000001A'), item('HA000001A > IA000002A', 2),
                      item('HA000001A > IA000002A > IA000003A', 3),
                      item('HA000001A > IA000002A > IA000003A > J-000007A', 0.5),
                      item('HA000001A > IA000002A > AB000005A', 7),
                      item('HA000001A > IA000002A > AB000005A > AB000006A', 11)]

    def test_three_stages_and_flatten_without_quantity_multiplication(self):
        project = build_project(self.items, self.db)
        by_part = {n.part: n for n in project.nodes}
        self.assertNotIn('AB000005A', by_part)
        self.assertEqual(by_part['AB000006A'].parent, by_part['IA000002A'].id)
        self.assertEqual(by_part['AB000006A'].quantity, '11')
        self.assertEqual(by_part['IA000003A'].quantity, '3')
        self.assertEqual(by_part['J-000007A'].quantity, '0.5')
        self.assertEqual(by_part['IA000003A'].stage, CORE)
        self.assertEqual(by_part['IA000003A'].route, 'CORE조립>BRAZING')
        self.assertEqual(by_part['IA000002A'].issue, TANK_WAREHOUSES[0])

    def test_ic_core_route_and_db_route_hint(self):
        self.items[2] = item('HA000001A > IA000002A > IC000004A')
        self.items = self.items[:3]
        self.db['routes'] = [{'parent_code': 'IA000002A', 'route_type': '대표경로', 'use_status': '사용',
                              'route_code': 'TANK조립&Leak Test', 'receipt_warehouse': '용접완료'}]
        project = build_project(self.items, self.db)
        self.assertEqual(project.nodes[2].route, 'CORE조립>가열로')
        self.assertEqual(project.nodes[1].route, 'TANK조립&Leak Test')
        self.assertEqual(project.nodes[1].receipt, '현장창고')

    def test_exceptional_parent_name_uses_db_production_stage(self):
        self.db['items']['IA000003A']['part_name'] = '예외 품명 ASSEMBLY'
        self.db['routes'] = [{'parent_code': 'IA000003A', 'route_type': '대표경로', 'use_status': '사용',
                              'route_code': 'CORE조립>BRAZING', 'receipt_warehouse': 'CORE창고'}]
        project = build_project(self.items, self.db)
        self.assertEqual(next(n.stage for n in project.nodes if n.part == 'IA000003A'), CORE)

    def test_finished_receipt_warehouse_is_enforced(self):
        project = build_project(self.items, self.db)
        project.nodes[0].receipt = '자재창고'
        self.assertTrue(any('완성품 입고창고' in e for e in output_tables(project, self.db)[2]))

    def test_move_delete_and_draft_keep_original_quantities(self):
        project = build_project(self.items, self.db)
        root, tank, core = project.nodes[:3]
        leaf = next(n for n in project.nodes if n.part == 'AB000006A')
        project.move(leaf.id, core.id)
        self.assertEqual(leaf.quantity, '11')
        with self.assertRaises(ValueError):
            project.move(tank.id, core.id)
        restored = Project.from_json(project.to_json())
        restored.delete(core.id, promote=True)
        self.assertEqual(restored.get(leaf.id).parent, tank.id)
        self.assertEqual(restored.get(leaf.id).quantity, '11')
        restored.delete(tank.id)
        self.assertEqual(len(restored.nodes), 1)

    def test_export_contract_two_sheets_and_blank_display_names(self):
        project = build_project(self.items, self.db)
        routes, bom, errors, warnings = output_tables(project, self.db)
        self.assertEqual(errors, [])
        self.assertEqual(len(routes), 3)
        self.assertTrue(all(r[1] == '' and r[2] == '대표경로' and r[5] == '사용' for r in routes))
        self.assertTrue(all(r[1] == '' and r[7] == '' and r[3] == 1 and r[8] == '사용' for r in bom))
        self.assertEqual(next(r for r in bom if r[6] == 'AB000006A')[9], 11)
        self.assertEqual(next(r for r in bom if r[0] == 'IA000002A')[4], '용접')
        for parent in {r[0] for r in bom}:
            seq = [r[5] for r in bom if r[0] == parent]
            self.assertEqual(seq, list(range(1, len(seq) + 1)))
        path = self.folder / 'result.xlsx'
        export_xlsx(project, self.db, path)
        wb = load_workbook(path)
        try:
            self.assertEqual(wb.sheetnames, ['경로유형정보', 'BOM정보'])
            self.assertEqual(wb['경로유형정보'].cell(2, 2).value, None)
            self.assertEqual(wb['경로유형정보'].cell(2, 5).value, '출하창고')
            self.assertEqual(wb['BOM정보'].max_column, 16)
        finally:
            wb.close()

    def test_invalid_quantity_warehouse_and_inactive_block_export(self):
        project = build_project(self.items, self.db)
        project.nodes[1].quantity = '0'
        project.nodes[1].issue = '임의창고'
        self.db['items']['IA000002A']['use_status'] = '미사용'
        errors = output_tables(project, self.db)[2]
        self.assertTrue(any('소진수량' in e for e in errors))
        self.assertTrue(any('출고창고' in e for e in errors))
        self.assertTrue(any('미사용' in e for e in errors))
        with self.assertRaises(ValueError):
            export_xlsx(project, self.db, self.folder / 'invalid.xlsx')

    def test_excluded_subtree_and_missing_names_are_explicit(self):
        self.db['excluded'].add('IA000003A')
        project = build_project(self.items, self.db)
        self.assertNotIn('J-000007A', [n.part for n in project.nodes])
        self.assertTrue(any('미사용/제외' in reason for reason in project.omitted))

    def test_source_parsers_reused_for_both_formats(self):
        change = self.folder / 'change.xlsx'
        wb = Workbook()
        ws = wb.active
        ws.append(['Level', 'Part Number', 'Quantity', 'Name'])
        ws.append([0, 'HA000001A', 1, 'COOLING MODULE'])
        ws.append([1, 'IA000002A', 2, 'RADIATOR ASSY'])
        wb.save(change)
        wb.close()
        parsed, names = source_items(change, '취탈리스트')
        self.assertEqual(parsed[1].quantity, 2)
        self.assertEqual(names['IA000002A'], 'RADIATOR ASSY')
        pdm = self.folder / 'pdm.xlsx'
        wb = Workbook()
        ws = wb.active
        ws.cell(10, 1, 'HA000001A')
        ws.cell(11, 1, 'Sub-Assembly/Part')
        for col, value in enumerate(['Level', 'Part Number', 'Quantity', 'Name'], 1):
            ws.cell(12, col, value)
        for col, value in enumerate([1, 'IA000002A', 2, 'RADIATOR ASSY'], 1):
            ws.cell(13, col, value)
        wb.save(pdm)
        wb.close()
        parsed, names = source_items(pdm, 'PDM')
        self.assertEqual(parsed[1].quantity, 2)
        self.assertEqual(build_project(parsed, self.db).nodes[1].stage, TANK)

    def test_erp_builders_still_share_rules_and_keep_fixed_quantities(self):
        from ERPComparatorChangeList import build_bom_upload_rows
        from ERPComparatorPDM import build_pdm_bom_upload_rows
        from BomUploadCommon import unit_for_part
        source = [item('HA000001A'), item('HA000001A > NZ000030', 9)]
        erp_pdm = build_pdm_bom_upload_rows(source)
        erp_change = build_bom_upload_rows(source, set())
        self.assertEqual(erp_pdm[0].quantity, 0.01)
        self.assertEqual(erp_change[0].quantity, 0.01)
        self.assertEqual(unit_for_part('NZ000030'), 'ROLL')
        self.assertEqual(unit_for_part('J-000007A'), 'kg')

    def test_mes_does_not_apply_erp_fixed_quantity(self):
        project = build_project([item('HA000001A'), item('HA000001A > NZ000030', 9)], self.db)
        child = project.nodes[1]
        self.assertEqual(child.quantity, '9')
        self.assertEqual(child.unit, 'EA')

    def test_material_classification_excludes_auxiliary_but_keeps_parts(self):
        self.db['items']['AB000006A']['item_category'] = '부자재'
        self.db['items']['IA000002A']['item_category'] = '부품'
        project = build_project(self.items, self.db)
        self.assertNotIn('AB000006A', [n.part for n in project.nodes])
        self.assertIn('IA000002A', [n.part for n in project.nodes])

    def test_duplicate_production_definitions_must_agree(self):
        project = build_project(self.items, self.db)
        import copy
        duplicate = copy.deepcopy(project.nodes[1])
        duplicate.id = 'duplicate-tank'
        project.nodes.append(duplicate)
        errors = output_tables(project, self.db)[2]
        self.assertTrue(any('서로 다릅니다' in e for e in errors))

    def test_cyclic_draft_is_rejected(self):
        project = build_project(self.items, self.db)
        project.nodes[0].parent = project.nodes[1].id
        with self.assertRaisesRegex(ValueError, '순환'):
            Project.from_json(project.to_json())


if __name__ == '__main__':
    unittest.main()
