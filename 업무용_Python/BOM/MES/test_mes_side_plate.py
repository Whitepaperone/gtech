
# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

import json
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest

from MESBomModel import Project, Node, CORE, MATERIAL, build_project, source_items, output_tables
from MESSidePlateCheck import thickness, side_plate_warnings
from MESChangeSource import read_change_models
from openpyxl import Workbook


class SidePlateTests(unittest.TestCase):
    def setUp(self):
        self.db = dict(items={'JA000001A': dict(part_name='MATERIAL, SIDE PLATE', raw_json=json.dumps({'규격': '1.00T*100*200'}))},
                       routes=[], bom=[], excluded=set())
        self.project = Project(nodes=[Node('core', None, 'IA000001A', 'CORE ASSY', CORE),
                                      Node('raw', 'core', 'JA000001A', 'MATERIAL, SIDE PLATE', MATERIAL)])
        self.project.side_plate_checks = [dict(core_part='IA000001A', plate_part='AB000001A', remark='AL 1.0T x 100', material_parts=[])]

    def test_decimal_equality_and_mismatch(self):
        self.assertEqual(side_plate_warnings(self.project, self.db), [])
        self.project.side_plate_checks[0]['remark'] = '1.25T x 100'
        warnings = side_plate_warnings(self.project, self.db)
        self.assertEqual(len(warnings), 1)
        self.assertIn('두께 불일치', warnings[0])
        self.assertIn('JA000001A', warnings[0])
        self.assertIn('1.25T', warnings[0])

    def test_legacy_missing_and_ambiguous_thickness_require_review(self):
        self.db['items']['JA000001A']['raw_json'] = json.dumps({'규격': 'AL 0.8t x 100'})
        warning = side_plate_warnings(self.project, self.db)[0]
        self.assertIn('규격 형식 확인', warning)
        self.assertIn('두께 불일치', warning)
        self.assertIsNone(thickness('1.0T / 2.0T'))
        self.project.side_plate_checks[0]['remark'] = ''
        self.assertIn('원본 Remark', side_plate_warnings(self.project, self.db)[0])

    def test_reused_core_reads_old_database_material_and_roundtrips(self):
        self.project.nodes = self.project.nodes[:1]
        self.project.nodes[0].reuse_existing = True
        self.db['bom'] = [dict(parent_code='IA000001A', child_code='JA000001A')]
        restored = Project.from_json(self.project.to_json())
        self.assertEqual(side_plate_warnings(restored, self.db), [])
        self.db['items']['JA000001A']['raw_json'] = json.dumps({'규격': '0.8T'})
        self.assertIn('두께 불일치', side_plate_warnings(restored, self.db)[0])
        self.assertTrue(any('두께 불일치' in w for w in output_tables(restored, self.db)[3]))

    def test_pdm_remark_survives_flatten_and_is_checked(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'pdm.xlsx'
            book = Workbook()
            ws = book.active
            ws.cell(10, 1, 'HA000001A')
            ws.cell(11, 1, 'Sub-Assembly/Part')
            for r, row in enumerate([
                ['Level', 'Part Number', 'Quantity', 'Name', 'Reamark'],
                [1, 'IA000002A', 1, 'RADIATOR ASSY', ''],
                [2, 'IA000001A', 1, 'CORE ASSY', ''],
                [3, 'AB000001A', 1, 'PLATE, SIDE', '1.2T x 100'],
                [4, 'JA000001A', 0.5, 'MATERIAL, SIDE PLATE', ''],
            ], 12):
                for c, value in enumerate(row, 1):
                    ws.cell(r, c, value)
            book.save(path)
            book.close()
            items, names = source_items(path, 'PDM')
            project = build_project(items, self.db, names)
            self.assertEqual(len(project.side_plate_checks), 1)
            self.assertEqual(project.side_plate_checks[0]['remark'], '1.2T x 100')
            self.assertIn('두께 불일치', side_plate_warnings(project, self.db)[0])

    def test_change_remark_uses_final_column_and_unchanged_left(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'change.xlsx'
            book = Workbook()
            ws = book.active
            ws.append(['구분', 'Level', 'Part Number', 'Quantity', 'Name', 'Remark', 'Level', 'Part Number', 'Quantity', 'Name', 'Remark'])
            ws.append(['C', 0, 'HA000001A', 1, 'COOLING MODULE', '', 0, 'HA000002A', 1, 'COOLING MODULE', ''])
            ws.append(['C', 1, 'AB000001A', 1, 'PLATE, SIDE', '0.8T', 1, 'AB000001A', 2, 'PLATE, SIDE', '1.25T'])
            ws.append(['', 1, 'AB000002A', 1, 'PLATE, SIDE', '1.0T', '', '', '', '', '9.0T'])
            book.save(path)
            book.close()
            _, items, _, _ = read_change_models(path)
            self.assertEqual(items[1].source_remark, '1.25T')
            self.assertEqual(items[2].source_remark, '1.0T')


if __name__ == '__main__':
    unittest.main()
