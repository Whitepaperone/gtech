
# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

import copy
import unittest
import json
import sqlite3
import tempfile
from pathlib import Path, PureWindowsPath
from urllib.parse import urlsplit
from SqlitePaths import readonly_uri

from MESBomLookup import bom_tree, search_parents, read_lookup_db, lookup_tables, export_lookup


class LookupTests(unittest.TestCase):
    def test_unc_readonly_uri_has_no_authority_and_keeps_escaping(self):
        uri = readonly_uri(PureWindowsPath(r'\\example-server\share\BOM #1.db'))
        parsed = urlsplit(uri)
        self.assertEqual(parsed.netloc, '')
        self.assertTrue(parsed.path.startswith('//example-server/'))
        self.assertIn('%20', uri)
        self.assertIn('%23', uri)
        self.assertEqual(parsed.query, 'mode=ro')

    def test_local_drive_readonly_uri(self):
        self.assertEqual(readonly_uri(PureWindowsPath('C:/data/bom.db')),
                         'file:///C:/data/bom.db?mode=ro')

    def setUp(self):
        self.db = {'bom': [
            dict(parent_code='HA000001A', child_code='IA000001A', consumption_qty='2',
                 route_name='finish', issue_warehouse='finish stock'),
            dict(parent_code='IA000001A', child_code='JA000001A', consumption_qty='3',
                 route_name='weld', issue_warehouse='raw stock'),
        ]}

    def test_search_partial_case_insensitive_and_exact_first(self):
        self.assertEqual(search_parents(self.db, ' ha000001a '), ['HA000001A'])
        self.assertEqual(search_parents(self.db, '000001'), ['HA000001A', 'IA000001A'])
        self.assertEqual(search_parents(self.db, 'missing'), [])

    def test_preserves_hierarchy_local_quantity_and_database(self):
        before = copy.deepcopy(self.db)
        rows = bom_tree(self.db, 'HA000001A')
        self.assertEqual(rows[0]['quantity'], '2')
        child = rows[0]['children'][0]
        self.assertEqual((child['part'], child['quantity'], child['route'], child['issue']),
                         ('JA000001A', '3', 'weld', 'raw stock'))
        self.assertEqual(self.db, before)
        self.assertEqual(bom_tree(self.db, 'unknown'), [])

    def test_routes_and_duplicate_process_rows_are_not_merged(self):
        self.db['bom'].append(dict(self.db['bom'][0]))
        self.db['bom'].append(dict(self.db['bom'][0], route_name='alternate'))
        rows = bom_tree(self.db, 'HA000001A')
        self.assertEqual(len(rows), 2)
        self.assertEqual(len(rows[0]['children']), 2)
        self.assertEqual(rows[1]['route'], 'alternate')

    def test_cycle_stops(self):
        self.db['bom'].append(dict(parent_code='JA000001A', child_code='HA000001A'))
        rows = bom_tree(self.db, 'HA000001A')
        cycle = rows[0]['children'][0]['children'][0]['children'][0]
        self.assertIn('순환 참조', cycle['note'])
        self.assertEqual(cycle['children'], [])

    def test_lookup_export_without_project_preserves_stored_rows(self):
        from openpyxl import load_workbook
        self.db.update(items={}, routes=[dict(parent_code='HA000001A', route_type='대표경로',
                                              route_code='finish', receipt_warehouse='stock', use_status='사용')])
        self.db['bom'][0].update(process_order=4, process_code='custom', child_sequence=8,
                                 consumption_unit='kg')
        self.db['bom'].append(dict(parent_code='UNRELATED', child_code='NO', consumption_qty='5'))
        routes, rows, items = lookup_tables(self.db, 'HA000001A')
        self.assertEqual(len(routes), 1)
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0][3:6], [4, 'custom', 8])
        self.assertEqual(rows[0][9:12], ['2', 'kg', 'finish stock'])
        self.assertEqual(rows[1][9], '3')
        self.assertEqual([r[0] for r in items], ['HA000001A', 'IA000001A', 'JA000001A'])
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / 'HA000001A_MES_BOM.xlsx'
            paths = export_lookup(self.db, 'HA000001A', output, ('BOM정보',))
            self.assertFalse(output.exists())
            self.assertEqual(len(list(Path(folder).iterdir())), 1)
            book = load_workbook(paths['BOM정보'])
            try:
                self.assertEqual(book.sheetnames, ['BOM정보'])
                self.assertEqual(book.active.cell(2, 6).value, 8)
                self.assertEqual(book.active.cell(3, 10).value, '3')
            finally:
                book.close()

    def test_lookup_export_rejects_cycles(self):
        self.db.update(items={}, routes=[])
        self.db['bom'].append(dict(parent_code='JA000001A', child_code='HA000001A'))
        with self.assertRaises(ValueError):
            lookup_tables(self.db, 'HA000001A')

    def test_accessory_lookup_export_uses_shipping_process(self):
        self.db.update(items={'HA000001A': dict(part_name='ACCESSORY SET', raw_json='{}')},
                       routes=[dict(parent_code='HA000001A', route_code='완성조립', route_type='대표경로', receipt_warehouse='출하창고')])
        routes, bom, items = lookup_tables(self.db, 'HA000001A')
        self.assertEqual(routes[0][3:5], ['출하-액세사리', '현장창고'])
        self.assertEqual(bom[0][2], '출하-액세사리')
        self.assertEqual(bom[0][4], '출하-액세사리')
        self.assertEqual(items[0][-1], '출하-액세사리')
        self.assertEqual(items[1][-1], '출하-액세사리')

    def test_saved_item_export_marks_inactive_even_without_master(self):
        from openpyxl import load_workbook
        self.db.update(items={}, routes=[], saved_items={'HA000001A': ['HA000001A', '', '', '', '미사용'] + [''] * 10})
        with tempfile.TemporaryDirectory() as folder:
            paths = export_lookup(self.db, 'HA000001A', Path(folder) / 'MES_BOM.xlsx', ('품목정보',))
            book = load_workbook(paths['품목정보'])
            try:
                cell = book['품목정보'].cell(2, 5)
                self.assertEqual(cell.value, '사용')
                self.assertEqual(cell.fill.fgColor.rgb, '00FFF2CC')
                self.assertIsNotNone(cell.comment)
            finally:
                book.close()
        self.assertEqual(self.db['saved_items']['HA000001A'][4], '미사용')

    def test_saved_lookup_latest_successful_parent_and_reused_children(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'mes.db'
            with sqlite3.connect(path) as conn:
                conn.execute('CREATE TABLE mes_bom(parent_code,child_code,consumption_qty)')
                conn.executemany('INSERT INTO mes_bom VALUES(?,?,?)', [('OLD', 'OLDCHILD', '1'), ('CORE', 'MATERIAL', '3')])
                conn.execute('CREATE TABLE mes_bom_draft_backups(id INTEGER PRIMARY KEY,project_json,bom_json,status)')
                project = {'nodes': [dict(part='NEW', stage='완성조립'),
                                     dict(part='CORE', stage='CORE', reuse_existing=True)]}
                def save(child, qty, status):
                    row = ['NEW', '', 'route', 1, 'process', 1, child, '', '사용', qty, 'EA', 'stock']
                    conn.execute('INSERT INTO mes_bom_draft_backups(project_json,bom_json,status) VALUES(?,?,?)',
                                 (json.dumps(project), json.dumps([row]), status))
                save('FIRST', '1', '저장 완료')
                save('CORE', '2', '저장 완료')
                save('FAILED', '9', '파일 저장 확인 필요')
            conn.close()
            db = read_lookup_db(path)
            rows = bom_tree(db, 'NEW')
            self.assertEqual(rows[0]['part'], 'CORE')
            self.assertEqual(rows[0]['quantity'], '2')
            self.assertEqual(rows[0]['children'][0]['part'], 'MATERIAL')
            self.assertEqual(search_parents(read_lookup_db(path, False), 'NEW'), [])
            self.assertEqual(len(read_lookup_db(path, False)['bom']), 2)


if __name__ == '__main__':
    unittest.main()
