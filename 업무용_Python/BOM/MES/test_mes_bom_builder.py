from __future__ import annotations

# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))


from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest

from MESBomModel import (FINISH, TANK, CORE, MATERIAL, ACCESSORY, ROUTES, TANK_WAREHOUSES,
                         Project, build_project, export_xlsx, output_tables, source_items, item_upload_rows,
                         ITEM_OUTPUT_HEADERS, tank_process_remark, BACKUP_SCHEMA)
import json
import sqlite3
from openpyxl import Workbook, load_workbook


def item(path, qty=1):
    return SimpleNamespace(path=path, part_number=path.split('>')[-1].strip(),
                           level=str(len(path.split('>')) - 1), quantity=qty)


class MESBuilderTests(unittest.TestCase):
    def test_split_mes_only_selected_files_with_single_sheet_and_backup(self):
        from MESBomExport import export_boms, mes_output_paths, erp_output_path
        from MESBomLookup import read_lookup_db, search_parents
        project = build_project(self.items, self.db)
        target = self.folder / 'HA000001A_MES_BOM_업로드.xlsx'
        backup = self.folder / 'backup.db'
        sqlite3.connect(backup).close()
        selected = ('BOM정보', '품목정보')
        result = export_boms(project, self.db, target, backup_db=backup, mes_sheets=selected)
        self.assertFalse(target.exists())
        self.assertFalse(erp_output_path(target).exists())
        self.assertFalse(mes_output_paths(target, ('경로유형정보',))['경로유형정보'].exists())
        for name, path in result['mes_paths'].items():
            book = load_workbook(path)
            try:
                self.assertEqual(book.sheetnames, [name])
                self.assertGreater(book.active.max_row, 1)
            finally:
                book.close()
        self.assertIn('HA000001A', search_parents(read_lookup_db(backup), 'HA000001A'))

    def test_split_erp_only_skips_mes_and_backup(self):
        from MESBomExport import export_boms, erp_output_path
        from unittest.mock import patch
        source = self.folder / 'source.xlsx'
        source.write_bytes(b'source')
        project = Project(source=str(source), kind='PDM')
        target = self.folder / 'MES_BOM.xlsx'
        backup = self.folder / 'should_not_exist.db'
        def run(source, output, **kwargs):
            Path(output).write_bytes(b'erp')
            return (1, 0, 0, 'PDM')
        with patch('ERPComparatorPDM.run', side_effect=run):
            result = export_boms(project, self.db, target, backup_db=backup,
                                 include_erp=True, mes_sheets=())
        self.assertIsNone(result['mes'])
        self.assertEqual(result['mes_paths'], {})
        self.assertFalse(target.exists())
        self.assertFalse(backup.exists())
        self.assertEqual(erp_output_path(target).read_bytes(), b'erp')

    def test_no_export_selection_creates_nothing(self):
        from MESBomExport import export_boms
        with self.assertRaises(ValueError):
            export_boms(Project(), self.db, self.folder / 'none.xlsx', mes_sheets=())
        self.assertEqual(list(self.folder.iterdir()), [])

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

    def test_standalone_accessory_build_export_and_filename(self):
        from MESBomEditor import Editor
        from MESBomExport import export_boms
        self.db['items']['AB000005A']['part_name'] = 'ACCESSORY SET'
        project = build_project([item('AB000005A'), item('AB000005A > AB000006A', 4)], self.db)
        root = project.primary_root()
        self.assertEqual(root.stage, ACCESSORY)
        self.assertIsNone(root.parent)
        self.assertEqual(root.receipt, '현장창고')
        self.assertEqual(root.route, '출하-액세사리')
        self.assertEqual(root.stage, '출하-액세사리')
        item_rows, _ = item_upload_rows(project, self.db)
        self.assertTrue(all(r[-1] == '출하-액세사리' for r in item_rows))
        self.assertEqual(item_rows[0][6], '현장창고')
        self.assertEqual(output_tables(project, self.db)[2], [])
        editor = SimpleNamespace(project=project)
        self.assertEqual(Editor.default_filename(editor, 'MES_BOM.xlsx'), 'AB000005A_MES_BOM.xlsx')
        result = export_boms(project, self.db, self.folder / 'accessory.xlsx', mes_sheets=('BOM정보',))
        self.assertTrue(result['mes_paths']['BOM정보'].is_file())
        self.assertEqual(Project.from_json(project.to_json()).primary_root().stage, ACCESSORY)

    def test_accessory_can_be_dragged_outside_main_root(self):
        self.db['items']['AB000005A']['part_name'] = 'ACCESSORY SET'
        project = build_project([item('HA000001A'), item('HA000001A > AB000005A'),
                                 item('HA000001A > AB000005A > AB000006A')], self.db)
        root = project.primary_root()
        accessory = next(n for n in project.nodes if n.stage == ACCESSORY)
        project.move(accessory.id, root.id)
        project.reorder(accessory.id, root.id, after=True)
        self.assertIsNone(accessory.parent)
        self.assertEqual(project.children(accessory.id)[0].part, 'AB000006A')
        self.assertEqual(output_tables(project, self.db)[2], [])

    def test_accessory_root_action_converts_material_and_preserves_children(self):
        project = build_project(self.items, self.db)
        core = next(n for n in project.nodes if n.stage == CORE)
        child = project.children(core.id)[0]
        before_quantity = child.quantity
        project.make_accessory_root(core.id)
        self.assertIsNone(core.parent)
        self.assertEqual((core.stage, core.route, core.receipt, core.remark),
                         (ACCESSORY, ACCESSORY, '현장창고', ACCESSORY))
        self.assertEqual(child.parent, core.id)
        self.assertEqual(child.quantity, before_quantity)
        self.assertEqual(output_tables(project, self.db)[2], [])

    def test_excluded_auxiliary_only_allowed_inside_accessory(self):
        self.db['items']['AB000005A']['part_name'] = 'ACCESSORY SET'
        self.db['items']['AB000006A']['item_category'] = '부자재'
        self.db['excluded'].add('AB000006A')
        project = build_project([item('HA000001A'), item('HA000001A > AB000006A'),
            item('HA000001A > AB000005A'), item('HA000001A > AB000005A > AB000006A', 5)], self.db)
        materials = [n for n in project.nodes if n.part == 'AB000006A']
        self.assertEqual(len(materials), 1)
        self.assertTrue(project.accessory_context(materials[0].id))
        project.exclusions['AB000006A'] = 'previously excluded'
        self.assertEqual(output_tables(project, self.db)[2], [])
        rows = output_tables(project, self.db)[1]
        self.assertEqual(next(r[9] for r in rows if r[6] == 'AB000006A'), 5)
        self.assertIn('AB000006A', self.db['excluded'])
        project.move(materials[0].id, project.primary_root().id)
        self.assertTrue(any('AB000006A' in e and '제외' in e for e in output_tables(project, self.db)[2]))

    def test_inactive_item_still_blocked_inside_accessory(self):
        self.db['items']['AB000005A']['part_name'] = 'ACCESSORY SET'
        project = build_project([item('AB000005A'), item('AB000005A > AB000006A')], self.db)
        self.db['items']['AB000006A']['use_status'] = '미사용'
        self.assertTrue(any('AB000006A' in e and '미사용' in e for e in output_tables(project, self.db)[2]))
        rebuilt = build_project([item('AB000005A'), item('AB000005A > AB000006A')], self.db)
        self.assertEqual(len(rebuilt.nodes), 1)

    def test_manual_add_excluded_item_to_accessory(self):
        from MESBomEditor import Editor
        from unittest.mock import Mock, patch
        self.db['items']['AB000005A']['part_name'] = 'ACCESSORY SET'
        project = build_project([item('AB000005A')], self.db)
        self.db['excluded'].add('AB000006A')
        parent = project.primary_root()
        editor = SimpleNamespace(project=project, selected=lambda: parent, root=None,
                                 database=lambda: self.db, remember=Mock(), refresh=Mock())
        with patch('MESBomEditor.simpledialog.askstring', return_value='AB000006A'), \
             patch('MESBomEditor.messagebox.showerror') as error:
            Editor.add(editor)
        error.assert_not_called()
        self.assertEqual(project.children(parent.id)[0].part, 'AB000006A')
        self.assertEqual(output_tables(project, self.db)[2], [])

    def test_editor_apply_accessory_stage_moves_to_zero(self):
        from MESBomEditor import Editor
        from unittest.mock import Mock
        project = build_project(self.items, self.db)
        node = next(n for n in project.nodes if n.part == 'AB000006A')
        fields = {key: Mock(get=Mock(return_value=getattr(node, key)))
                  for key in ('part', 'name', 'stage', 'quantity', 'unit', 'route', 'receipt', 'issue', 'remark')}
        fields['stage'].get.return_value = ACCESSORY
        editor = SimpleNamespace(project=project, selected=lambda: node, fields=fields,
                                 reuse_flag=Mock(get=Mock(return_value=False)),
                                 remember=Mock(), refresh=Mock())
        self.assertTrue(Editor.apply(editor))
        self.assertIsNone(node.parent)
        self.assertEqual((node.route, node.receipt, node.remark), (ACCESSORY, '현장창고', ACCESSORY))
        self.assertEqual(output_tables(project, self.db)[2], [])

    def test_editor_accessory_can_drop_on_blank_area(self):
        from MESBomEditor import Editor
        from unittest.mock import Mock
        self.db['items']['AB000005A']['part_name'] = 'ACCESSORY SET'
        project = build_project([item('HA000001A'), item('HA000001A > AB000005A'),
                                 item('HA000001A > AB000005A > AB000006A', 3)], self.db)
        node = next(n for n in project.nodes if n.stage == ACCESSORY)
        project.move(node.id, project.primary_root().id)
        before = project.to_json()
        editor = SimpleNamespace(project=project, tree=Mock(identify_row=Mock(return_value='')),
                                 drag_id=node.id, undo_stack=[], refresh=Mock(), dirty=False)
        Editor.drop(editor, SimpleNamespace(y=500))
        self.assertIsNone(node.parent)
        self.assertEqual(editor.undo_stack, [before])
        self.assertEqual(project.children(node.id)[0].quantity, '3')

    def test_legacy_accessory_draft_uses_new_route_warehouse_and_remark(self):
        self.db['items']['AB000005A']['part_name'] = 'ACCESSORY SET'
        project = build_project([item('AB000005A'), item('AB000005A > AB000006A')], self.db)
        data = json.loads(project.to_json())
        data['nodes'][0].update(stage='ACCESSORY SET', route='완성조립', receipt='출하창고', remark='old')
        restored = Project.from_json(json.dumps(data))
        routes, bom, errors, _ = output_tables(restored, self.db)
        self.assertEqual(errors, [])
        self.assertEqual(routes[0][3:5], ['출하-액세사리', '현장창고'])
        self.assertEqual(bom[0][2], '출하-액세사리')
        self.assertEqual(bom[0][4], '출하-액세사리')
        self.assertEqual(item_upload_rows(restored, self.db)[0][0][-1], '출하-액세사리')

    def test_reorder_preserves_subtree_and_export_sequence(self):
        project = build_project(self.items, self.db)
        nodes = {n.part: n for n in project.nodes}
        core, material = nodes['IA000003A'], nodes['AB000006A']
        tank = nodes['IA000002A']
        project.reorder(material.id, core.id)
        self.assertEqual([n.part for n in project.children(tank.id)], [material.part, core.part])
        self.assertEqual(project.children(core.id)[0].part, 'J-000007A')
        self.assertEqual(material.quantity, '11')
        restored = Project.from_json(project.to_json())
        rows = [r for r in output_tables(restored, self.db)[1] if r[0] == tank.part]
        self.assertEqual([(r[6], r[5]) for r in rows], [(material.part, 1), (core.part, 2)])
        project.reorder(material.id, core.id, after=True)
        self.assertEqual([n.part for n in project.children(tank.id)], [core.part, material.part])

    def test_shift_sibling_preserves_children_and_export_order(self):
        project = build_project(self.items, self.db)
        nodes = {n.part: n for n in project.nodes}
        core, material, tank = nodes['IA000003A'], nodes['AB000006A'], nodes['IA000002A']
        before = project.to_json()
        self.assertFalse(project.shift_sibling(core.id, -1))
        self.assertEqual(project.to_json(), before)
        self.assertTrue(project.shift_sibling(core.id, 1))
        self.assertEqual([n.part for n in project.children(tank.id)], [material.part, core.part])
        self.assertEqual(project.children(core.id)[0].part, 'J-000007A')
        self.assertEqual(core.parent, tank.id)
        rows = [r for r in output_tables(project, self.db)[1] if r[0] == tank.part]
        self.assertEqual([(r[6], r[5]) for r in rows], [(material.part, 1), (core.part, 2)])
        self.assertFalse(project.shift_sibling(core.id, 1))
        self.assertTrue(project.shift_sibling(core.id, -1))
        self.assertEqual([n.part for n in project.children(tank.id)], [core.part, material.part])
        self.assertEqual(project.children(core.id)[0].part, 'J-000007A')

    def test_invalid_reorder_does_not_modify_project(self):
        project = build_project(self.items, self.db)
        nodes = {n.part: n for n in project.nodes}
        before = project.to_json()
        with self.assertRaises(ValueError):
            project.reorder(nodes['IA000002A'].id, nodes['J-000007A'].id)
        self.assertEqual(project.to_json(), before)

    def test_tank_root_builds_core_and_exports_without_finish(self):
        items = [item('IA000002A'), item('IA000002A > IA000003A', 2),
                 item('IA000002A > IA000003A > J-000007A', 0.5)]
        project = build_project(items, self.db)
        root, core, material = project.nodes
        self.assertEqual(root.stage, TANK)
        self.assertIsNone(root.parent)
        self.assertEqual(root.receipt, '현장창고')
        self.assertEqual(core.parent, root.id)
        self.assertEqual(material.parent, core.id)
        routes, bom, errors, _ = output_tables(project, self.db)
        self.assertEqual(errors, [])
        self.assertEqual(len(routes), 2)
        self.assertEqual(len(bom), 2)
        target = self.folder / 'tank.xlsx'
        export_xlsx(project, self.db, target)
        self.assertTrue(target.is_file())

    def test_exceptional_root_uses_tank_route_from_db(self):
        self.db['items']['IA000002A']['part_name'] = '예외 제품'
        self.db['routes'] = [dict(parent_code='IA000002A', route_type='대표경로',
                                 use_status='사용', route_code='TANK조립&Leak Test', receipt_warehouse='현장창고')]
        project = build_project([item('IA000002A'), item('IA000002A > AB000006A')], self.db)
        self.assertEqual(project.nodes[0].stage, TANK)
        self.assertEqual(output_tables(project, self.db)[2], [])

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
        self.assertTrue(all(r[12] == '미사용' and r[14] == '메인' for r in bom))
        self.assertEqual(next(r for r in bom if r[6] == 'AB000006A')[9], 11)
        self.assertEqual(next(r for r in bom if r[0] == 'IA000002A')[4], '용접')
        for parent in {r[0] for r in bom}:
            seq = [r[5] for r in bom if r[0] == parent]
            self.assertEqual(seq, list(range(1, len(seq) + 1)))
        path = self.folder / 'result.xlsx'
        export_xlsx(project, self.db, path)
        wb = load_workbook(path)
        try:
            self.assertEqual(wb.sheetnames, ['경로유형정보', 'BOM정보', '품목정보'])
            self.assertEqual(wb['경로유형정보'].cell(2, 2).value, None)
            self.assertEqual(wb['경로유형정보'].cell(2, 5).value, '출하창고')
            self.assertEqual(wb['BOM정보'].max_column, 16)
            self.assertNotIn('비고', [c.value for c in wb['BOM정보'][1]])
            self.assertEqual(wb['품목정보'].max_column, 15)
            self.assertEqual(wb['품목정보'].cell(1, 15).value, '비고')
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

    def test_remarks_follow_finish_warehouse_and_tank_route(self):
        project = build_project(self.items, self.db)
        root, tank = project.nodes[:2]
        tank.issue = TANK_WAREHOUSES[2]
        tank.route = 'TANK조립&Leak Test'
        material = next(n for n in project.nodes if n.part == 'AB000006A')
        project.move(material.id, root.id)
        rows = item_upload_rows(project, self.db)[0]
        self.assertEqual(next(r[-1] for r in rows if r[0] == tank.part), TANK_WAREHOUSES[2])
        self.assertEqual(next(r[-1] for r in rows if r[0] == material.part), TANK_WAREHOUSES[2])
        core = next(n for n in project.nodes if n.stage == CORE)
        self.assertEqual(next(r[-1] for r in rows if r[0] == core.part), 'TANK 조립')
        tank.route = '용접>Leak Test'
        self.assertEqual(next(r[-1] for r in item_upload_rows(project, self.db)[0] if r[0] == core.part), 'AL 용접')
        material.remark = '직접 지정 비고'
        restored = Project.from_json(project.to_json())
        self.assertEqual(next(r[-1] for r in item_upload_rows(restored, self.db)[0] if r[0] == material.part), '직접 지정 비고')

    def test_item_info_master_fields_and_extra_raw_values(self):
        info = self.db['items']['AB000006A']
        info['item_type'], info['item_category'] = '부품', '제조품'
        extra = {'재고단위': 'EA', '로트크기': '20', '개별번호사용유무': '미사용', '생산로트룰': 'LOT-A',
                 '그룹로트룰': 'GROUP-A', '리드타임': '3', '일일생산량': '500'}
        info['raw_json'] = json.dumps(extra, ensure_ascii=False)
        project = build_project(self.items, self.db)
        rows, errors = item_upload_rows(project, self.db)
        self.assertEqual(errors, [])
        row = next(r for r in rows if r[0] == 'AB000006A')
        mapped = dict(zip(ITEM_OUTPUT_HEADERS, row))
        self.assertEqual(mapped['품명'], '제관')
        self.assertEqual(mapped['품목유형'], '부품')
        self.assertEqual(mapped['품목구분'], '제조품')
        self.assertEqual(mapped['사용유무'], '사용')
        for header, value in extra.items():
            self.assertEqual(mapped[header], value)
        self.assertEqual(mapped['비고'], 'AL 용접')

    def test_item_only_export_activates_and_highlights_inactive_master(self):
        from MESBomExport import export_boms
        project = build_project(self.items, self.db)
        self.db['items']['AB000006A']['use_status'] = '미사용'
        self.db['items']['AB000006A']['raw_json'] = json.dumps({'개별번호사용유무': '미사용'})
        rows, _ = item_upload_rows(project, self.db)
        self.assertEqual(next(r[4] for r in rows if r[0] == 'AB000006A'), '사용')
        self.assertTrue(any('미사용' in e for e in output_tables(project, self.db)[2]))
        result = export_boms(project, self.db, self.folder / 'MES_BOM.xlsx', mes_sheets=('품목정보',))
        book = load_workbook(result['mes_paths']['품목정보'])
        try:
            ws = book['품목정보']
            self.assertEqual([c.value for c in ws[1]], ITEM_OUTPUT_HEADERS)
            changed_row = next(row for row in ws.iter_rows(min_row=2) if row[0].value == 'AB000006A')
            self.assertEqual(changed_row[4].value, '사용')
            self.assertEqual(changed_row[4].fill.fgColor.rgb, '00FFF2CC')
            self.assertIn('미사용 → 사용', changed_row[4].comment.text)
            self.assertEqual(changed_row[9].value, '미사용')
            active_row = next(row for row in ws.iter_rows(min_row=2) if row[0].value == 'HA000001A')
            self.assertIsNone(active_row[4].comment)
        finally:
            book.close()
        self.assertEqual(self.db['items']['AB000006A']['use_status'], '미사용')

    def test_unknown_item_only_code_and_remark_are_filled(self):
        project = build_project(self.items, self.db)
        del self.db['items']['AB000006A']
        row = next(r for r in item_upload_rows(project, self.db)[0] if r[0] == 'AB000006A')
        self.assertEqual(row[1:-1], [''] * 13)
        self.assertEqual(row[-1], 'AL 용접')

    def test_copper_core_prefix_and_child_prefix_fallback(self):
        project = build_project(self.items, self.db)
        tank = next(n for n in project.nodes if n.stage == TANK)
        core = next(n for n in project.nodes if n.stage == CORE)
        core.part = 'IC000003A'
        self.assertEqual(tank_process_remark(project, tank, self.db), 'CU 용접')
        core.part = 'I-000003A'
        for child in list(project.children(core.id)):
            project.delete(child.id)
        self.db['bom'].append({'parent_code': core.part, 'child_code': 'JC000099A'})
        self.assertEqual(tank_process_remark(project, tank, self.db), 'CU 용접')
        tank.route = 'TANK조립&Leak Test'
        self.assertEqual(tank_process_remark(project, tank, self.db), 'TANK 조립')

    def test_unclear_material_type_requires_item_remark_selection(self):
        project = build_project(self.items, self.db)
        tank = next(n for n in project.nodes if n.stage == TANK)
        core = next(n for n in project.nodes if n.stage == CORE)
        tank.part = 'I-000002A'
        core.part = 'I-000003A'
        project.nodes = [n for n in project.nodes if n.id == tank.id or n.parent != core.id]
        self.assertTrue(any('직접 선택' in e for e in item_upload_rows(project, self.db)[1]))
        for child in project.children(tank.id):
            child.remark = 'CU 용접'
        self.assertEqual(item_upload_rows(project, self.db)[1], [])

    def test_legacy_backup_schema_gets_item_info_snapshot(self):
        path = self.folder / 'legacy.db'
        conn = sqlite3.connect(path)
        conn.execute(BACKUP_SCHEMA.replace(", items_json TEXT NOT NULL DEFAULT '[]'", ''))
        conn.close()
        project = build_project(self.items, self.db)
        export_xlsx(project, self.db, self.folder / 'three.xlsx', backup_db=path)
        conn = sqlite3.connect(path)
        try:
            stored = json.loads(conn.execute('SELECT items_json FROM mes_bom_draft_backups').fetchone()[0])
            self.assertEqual(len(stored), len({n.part for n in project.nodes}))
            self.assertTrue(all(len(row) == 15 for row in stored))
        finally:
            conn.close()

    def erp_source(self, kind):
        path = self.folder / f'original_{kind}.xlsx'
        wb = Workbook()
        wb.active.title = 'IGNORE'
        ws = wb.create_sheet('MODEL')
        if kind == 'PDM':
            ws.cell(10, 1, 'HA000001A')
            ws.cell(11, 1, 'Sub-Assembly/Part')
            for col, value in enumerate(['Level', 'Part Number', 'Quantity'], 1):
                ws.cell(12, col, value)
            for col, value in enumerate([1, 'NZ000030', 9], 1):
                ws.cell(13, col, value)
        else:
            ws.append(['Level', 'Part Number', 'Quantity'])
            ws.append([0, 'HA000001A', 1])
            ws.append([1, 'NZ000030', 9])
        wb.save(path)
        wb.close()
        project = build_project(self.items, self.db)
        project.source, project.kind, project.source_sheet = str(path), kind, 'MODEL'
        return project

    def test_paired_exports_dispatch_real_erp_functions_and_preserve_original(self):
        from MESBomExport import export_boms, erp_output_path
        for kind in ('PDM', '취탈리스트'):
            project = self.erp_source(kind)
            before = Path(project.source).read_bytes()
            restored = Project.from_json(project.to_json())
            self.assertEqual(restored.source_sheet, 'MODEL')
            target = self.folder / f'{kind}_HA000001A_MES_BOM_업로드.xlsx'
            result = export_boms(restored, self.db, target, include_erp=True, erp_db=self.folder / 'missing.db')
            self.assertTrue(target.is_file())
            self.assertEqual(Path(result['erp']['path']), erp_output_path(target))
            self.assertFalse(result['erp']['db_used'])
            self.assertEqual(result['erp']['rows'], 1)
            self.assertEqual(Path(project.source).read_bytes(), before)
            wb = load_workbook(result['erp']['path'])
            try:
                self.assertEqual(wb[result['erp']['sheet']].cell(2, 2).value, 'NZ000030')
                self.assertEqual(wb[result['erp']['sheet']].cell(2, 4).value, 0.01)
            finally:
                wb.close()

    def test_unchecked_erp_does_not_require_source_or_create_erp_file(self):
        from MESBomExport import export_boms, erp_output_path
        target = self.folder / 'HA000001A_MES_BOM_업로드.xlsx'
        result = export_boms(build_project(self.items, self.db), self.db, target)
        self.assertIsNone(result['erp'])
        self.assertFalse(erp_output_path(target).exists())

    def test_erp_generation_failure_keeps_existing_mes_file(self):
        from MESBomExport import export_boms
        from unittest.mock import patch
        project = self.erp_source('PDM')
        target = self.folder / 'HA000001A_MES_BOM_업로드.xlsx'
        target.write_bytes(b'previous MES export')
        with patch('ERPComparatorPDM.run', side_effect=ValueError('ERP parse failed')):
            with self.assertRaisesRegex(ValueError, 'ERP parse failed'):
                export_boms(project, self.db, target, include_erp=True)
        self.assertEqual(target.read_bytes(), b'previous MES export')

    def test_mes_failure_does_not_replace_existing_erp_file(self):
        from MESBomExport import export_boms, erp_output_path
        from unittest.mock import patch
        project = self.erp_source('PDM')
        target = self.folder / 'HA000001A_MES_BOM_업로드.xlsx'
        erp_output_path(target).write_bytes(b'previous ERP export')
        with patch('MESBomExport.export_xlsx', side_effect=ValueError('MES failed')):
            with self.assertRaisesRegex(ValueError, 'MES failed'):
                export_boms(project, self.db, target, include_erp=True, erp_db=self.folder / 'missing.db')
        self.assertEqual(erp_output_path(target).read_bytes(), b'previous ERP export')
        self.assertEqual(list(self.folder.glob('*.tmp.xlsx')), [])

    def test_excluded_subtree_and_missing_names_are_explicit(self):
        self.db['excluded'].add('IA000003A')
        project = build_project(self.items, self.db)
        self.assertNotIn('J-000007A', [n.part for n in project.nodes])
        self.assertTrue(any('미사용/제외' in reason for reason in project.omitted))

    def test_inactive_design_assy_is_flattened_without_dropping_children(self):
        self.db['items']['AB000005A']['use_status'] = '미사용'
        project = build_project(self.items, self.db)
        nodes = {n.part: n for n in project.nodes}
        self.assertNotIn('AB000005A', nodes)
        self.assertEqual(nodes['AB000006A'].parent, nodes['IA000002A'].id)
        self.assertEqual(nodes['AB000006A'].quantity, '11')
        self.assertTrue(any('미사용 중간 ASSY만 생략' in s for s in project.omitted))
        self.assertEqual(output_tables(project, self.db)[2], [])

    def test_inactive_production_core_still_blocks_its_subtree(self):
        self.db['items']['IA000003A']['use_status'] = '미사용'
        project = build_project(self.items, self.db)
        self.assertNotIn('IA000003A', [n.part for n in project.nodes])
        self.assertNotIn('J-000007A', [n.part for n in project.nodes])

    def test_source_production_name_and_existing_custom_route_are_preserved(self):
        self.db['items']['IA000002A']['part_name'] = 'THERMAL (RADIATOR)'
        self.db['routes'] = [dict(parent_code='IA000002A', route_type='대표경로',
                                 route_code='CLINCHING', receipt_warehouse='현장창고', use_status='사용')]
        project = build_project(self.items, self.db, {'IA000002A': 'RADIATOR ASSY'})
        tank = next(n for n in project.nodes if n.part == 'IA000002A')
        self.assertEqual(tank.stage, TANK)
        self.assertEqual(tank.route, 'CLINCHING')
        self.assertEqual(output_tables(project, self.db)[2], [])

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
