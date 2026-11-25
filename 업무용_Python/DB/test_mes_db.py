
# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[1]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

import sqlite3
import tempfile
import unittest
from contextlib import closing
from pathlib import Path

from MESDbManager import (BOM_HEADERS, ROUTE_HEADERS, connect, set_exclusion, update_db,
                          parse_part, previous_bom_versions, ITEM_HEADERS, update_items, item_status, update_files,
                          production_parent)
import json
from openpyxl import Workbook


class MESDbTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.folder = Path(self.tmp.name)
        self.db = self.folder / 'test.db'
        self.route = self.folder / 'routes.xlsx'
        self.bom = self.folder / 'bom.xlsx'

    def files(self, routes=None, bom=None):
        for path, headers, rows in [
            (self.route, ROUTE_HEADERS, routes if routes is not None else [self.r()]),
            (self.bom, BOM_HEADERS, bom if bom is not None else [self.b()]),
        ]:
            wb = Workbook()
            wb.active.append(headers)
            for row in rows:
                wb.active.append(row)
            wb.save(path)
            wb.close()

    def r(self, parent='001-A', status='사용'):
        return [parent, '모품명', '대표경로', 'P01', '제품창고', status]

    def b(self, parent='001-A', child='0002'):
        return [parent, '모품명', 'P01', 10, 'PROCESS10', 1, child, '자품명', 'N',
                0.25, 'EA', '자재창고', 'Y', 0, '원자재', 0]

    def update(self, **kwargs):
        return update_db(self.db, self.route, self.bom, **kwargs)

    def count(self, table):
        with closing(sqlite3.connect(self.db)) as conn:
            return conn.execute('SELECT COUNT(*) FROM ' + table).fetchone()[0]

    def item_file(self, rows):
        path = self.folder / 'items.xlsx'
        wb = Workbook()
        wb.active.append(ITEM_HEADERS + ['도번', '비고'])
        for row in rows:
            wb.active.append(row)
        wb.save(path)
        wb.close()
        return path

    def test_independent_route_then_bom_and_route_refresh(self):
        self.files()
        update_files(self.db, {'경로': self.route})
        self.assertEqual(self.count('mes_routes'), 1)
        self.assertEqual(self.count('mes_bom'), 0)
        update_files(self.db, {'BOM': self.bom})
        self.assertEqual(self.count('mes_bom'), 1)
        update_files(self.db, {'경로': self.route})
        self.assertEqual(self.count('mes_bom'), 1)
        self.files(routes=[self.r(status='미사용')])
        update_files(self.db, {'경로': self.route})
        self.assertEqual(self.count('mes_bom'), 0)

    def test_headers_accept_linebreak_spaces_fullwidth(self):
        self.files()
        wb = Workbook()
        ws = wb.active
        ws.append(['\ufeff품목 코드（코드）', '품목\n코드',
                   '경로 유형', '경로\n코드', '입고\u00a0창고', '사용\u200b유무'])
        ws.append(self.r())
        wb.save(self.route)
        wb.close()
        update_files(self.db, {'경로': self.route, 'BOM': self.bom})
        self.assertEqual(self.count('mes_bom'), 1)

    def test_header_failure_explains_missing_and_selected_type(self):
        self.files()
        with self.assertRaises(ValueError) as error:
            update_files(self.db, {'품목': self.route})
        message = str(error.exception)
        self.assertIn('선택한 종류(품목)', message)
        self.assertIn('누락 헤더', message)
        self.assertIn('감지된 파일 종류: 경로', message)
        self.assertIn('1행', message)

    def test_combined_import_rolls_back_items_when_bom_fails(self):
        self.files()
        items = self.item_file([['0002', '자품명', '부품', '구매품', '사용', '', '', '', '']])
        with self.assertRaises(ValueError):
            update_files(self.db, {'품목': items, 'BOM': self.bom})
        self.assertEqual(self.count('mes_item_master'), 0)
        self.assertEqual(self.count('mes_item_imports'), 0)
        update_files(self.db, {'품목': items, '경로': self.route, 'BOM': self.bom}, preview=True)
        self.assertEqual(self.count('mes_item_master'), 0)
        self.assertEqual(self.count('mes_routes'), 0)
        update_files(self.db, {'품목': items, '경로': self.route, 'BOM': self.bom})
        self.assertEqual(self.count('mes_bom'), 1)
        self.assertEqual(self.count('mes_item_master'), 1)

    def test_initial_keeps_all_original_rows_and_allows_missing_routes(self):
        route = self.r('OTHER')
        deleted = self.b('DELETED')
        deleted[7] = ''
        self.files([route], [self.b(), deleted])
        report = update_files(self.db, {'경로': self.route, 'BOM': self.bom}, initial=True)
        self.assertEqual(report['초기 원본 전체 등록']['건수'], 3)
        self.assertEqual(self.count('mes_initial_rows'), 3)
        self.assertEqual(self.count('mes_bom'), 0)
        self.assertEqual(self.count('mes_routes'), 1)
        with self.assertRaisesRegex(ValueError, '경로정보'):
            update_files(self.db, {'BOM': self.bom})

    def test_initial_duplicate_routes_and_missing_production_are_preserved(self):
        first, second, production = self.r(), self.r(), self.r('AB123456A')
        second[3] = 'OTHER_ROUTE'
        production[3] = 'INNER FIN'
        self.files([first, second, production], [self.b()])
        update_files(self.db, {'경로': self.route, 'BOM': self.bom}, initial=True)
        self.assertEqual(self.count('mes_initial_rows'), 4)
        self.assertEqual(self.count('mes_routes'), 0)
        self.assertEqual(self.count('mes_bom'), 0)
        with self.assertRaises(ValueError):
            update_files(self.db, {'경로': self.route, 'BOM': self.bom})

    def test_initial_preview_rolls_back_archive_and_normal_rows(self):
        self.files()
        update_files(self.db, {'경로': self.route, 'BOM': self.bom}, preview=True, initial=True)
        self.assertEqual(self.count('mes_initial_rows'), 0)
        self.assertEqual(self.count('mes_routes'), 0)
        update_files(self.db, {'경로': self.route, 'BOM': self.bom}, initial=True)
        self.assertEqual(self.count('mes_bom'), 1)

    def test_inactive_parent_without_route_is_filtered_not_error(self):
        self.files()
        items = self.item_file([['001-A', '모품명', '제품', '제조품', '미사용', '', '', '', '']])
        update_items(self.db, items)
        result = update_files(self.db, {'BOM': self.bom})
        self.assertEqual(result['경로/BOM']['집계']['bom_filtered'], 1)
        self.assertIn('미사용', result['경로/BOM']['제외내역'][0][-1])
        self.assertEqual(self.count('mes_bom'), 0)

    def test_same_batch_inactive_parent_needs_no_route(self):
        self.files()
        items = self.item_file([['001-A', '모품명', '제품', '제조품', '미사용', '', '', '', '']])
        update_files(self.db, {'품목': items, 'BOM': self.bom})
        self.assertEqual(self.count('mes_item_master'), 1)
        self.assertEqual(self.count('mes_routes'), 0)
        self.assertEqual(self.count('mes_bom'), 0)

    def test_production_route_parent_lookup_and_child_unchanged(self):
        parent = 'AB123456A'
        for code in ('TUBE   ASSY & FLUX', 'INNER   FIN', 'TUBE   PLATE절단>TUBE PLATE FLUX'):
            route, bom = self.r(parent), self.b(parent, 'CHILD')
            route[3] = bom[2] = code
            self.files([route], [bom])
            items = self.item_file([['S-' + parent, '생산품목', '반제품', '제조품', '사용', '', '', '', '']])
            update_files(self.db, {'품목': items, '경로': self.route, 'BOM': self.bom})
            with connect(self.db) as conn:
                self.assertEqual(conn.execute('SELECT parent_code,child_code FROM mes_bom').fetchall(), [('S-' + parent, 'CHILD')])
                self.assertEqual(conn.execute('SELECT parent_code FROM mes_routes').fetchall(), [('S-' + parent,)])
            # BOM 단독 갱신도 생산품번의 DB 경로를 참조한다.
            update_files(self.db, {'BOM': self.bom})
        self.assertEqual(production_parent('S-' + parent, 'INNER FIN'), 'S-' + parent)
        self.assertEqual(production_parent(parent, '일반경로'), parent)
        self.assertEqual(parse_part('S-AB123456A-OP1')[:4], ('S-AB123456', 'A', 1, 'OP1'))

    def test_missing_production_parent_rejected_and_inactive_target_filtered(self):
        route, bom = self.r('AB123456A'), self.b('AB123456A')
        route[3] = bom[2] = 'INNER FIN'
        self.files([route], [bom])
        with self.assertRaisesRegex(ValueError, '생산품번 S-AB123456A'):
            update_files(self.db, {'경로': self.route, 'BOM': self.bom})
        self.assertEqual(self.count('mes_routes'), 0)
        items = self.item_file([['S-AB123456A', '생산품목', '반제품', '제조품', '미사용', '', '', '', '']])
        update_files(self.db, {'품목': items, 'BOM': self.bom})
        self.assertEqual(self.count('mes_bom'), 0)

    def test_production_resolution_checks_original_item_first(self):
        route, bom = self.r('AB123456A'), self.b('AB123456A')
        route[3] = bom[2] = 'INNER FIN'
        self.files([route], [bom])
        items = self.item_file([['AB123456A', '발주품목', '부품', '구매품', '미사용', '', '', '', '']])
        result = update_files(self.db, {'품목': items, '경로': self.route, 'BOM': self.bom})
        self.assertEqual(result['경로/BOM']['집계']['bom_saved'], 0)
        self.assertEqual(self.count('mes_routes'), 0)
        # S- 품번이 존재하더라도 원품목 미사용 판단이 우선한다.
        items = self.item_file([['S-AB123456A', '생산품목', '반제품', '제조품', '사용', '', '', '', '']])
        update_items(self.db, items)
        update_files(self.db, {'BOM': self.bom})
        self.assertEqual(self.count('mes_bom'), 0)

    def test_explicit_production_route_ignores_leftover_order_route(self):
        parent = 'AB123456A'
        order, production = self.r(parent), self.r('S-' + parent)
        order[3] = production[3] = 'INNER FIN'
        order[5] = '미사용'
        bom = self.b(parent)
        bom[2] = 'INNER FIN'
        self.files([order, production], [bom])
        result = update_files(self.db, {'경로': self.route, 'BOM': self.bom})
        self.assertEqual(result['경로/BOM']['집계']['route_filtered'], 1)
        with connect(self.db) as conn:
            self.assertEqual(conn.execute('SELECT parent_code FROM mes_routes').fetchall(), [('S-' + parent,)])
            self.assertEqual(conn.execute('SELECT parent_code FROM mes_bom').fetchall(), [('S-' + parent,)])
        order[5] = '사용'
        self.files([order, production], [bom])
        update_files(self.db, {'경로': self.route, 'BOM': self.bom})
        self.assertEqual(self.count('mes_routes'), 1)

    def test_real_production_representative_duplicates_still_rejected(self):
        order, first, second = self.r('AB123456A'), self.r('S-AB123456A'), self.r('S-AB123456A')
        order[3] = first[3] = 'INNER FIN'
        second[3] = 'TUBE ASSY & FLUX'
        self.files([order, first, second], [])
        with self.assertRaisesRegex(ValueError, '대표경로가 중복'):
            update_files(self.db, {'경로': self.route})
        self.assertEqual(self.count('mes_routes'), 0)

    def test_production_resolution_checks_inactive_route_before_s_lookup(self):
        route, bom = self.r('AB123456A', status='미사용'), self.b('AB123456A')
        route[3] = bom[2] = 'TUBE ASSY & FLUX'
        self.files([route], [bom])
        items = self.item_file([['AB123456A', '발주품목', '부품', '구매품', '사용', '', '', '', '']])
        result = update_files(self.db, {'품목': items, '경로': self.route, 'BOM': self.bom})
        self.assertEqual(result['경로/BOM']['집계']['bom_filtered'], 1)
        self.assertIn('미사용 경로', result['경로/BOM']['제외내역'][-1][-1])
        self.assertEqual(self.count('mes_routes'), 0)
        self.assertEqual(self.count('mes_bom'), 0)
        update_files(self.db, {'경로': self.route})
        # 사용 경로로 전환되면 비로소 S- 생산품번이 필요하다.
        route[5] = '사용'
        self.files([route], [bom])
        with self.assertRaisesRegex(ValueError, '생산품번 S-AB123456A'):
            update_files(self.db, {'경로': self.route, 'BOM': self.bom})

    def test_unused_child_without_route_skips_but_active_row_requires_route(self):
        self.files()
        items = self.item_file([['0002', '자품명', '부품', '구매품', '미사용', '', '', '', '']])
        update_items(self.db, items)
        update_files(self.db, {'BOM': self.bom})
        self.files(bom=[self.b(), self.b(child='ACTIVE')])
        with self.assertRaisesRegex(ValueError, '경로정보'):
            update_files(self.db, {'BOM': self.bom})

    def test_item_master_preserves_raw_and_missing_is_unknown(self):
        path = self.item_file([['AB123456A', '품명', '부재료', '구매품', '사용', '입고창고', '출고창고', 'DWG001', '메모']])
        update_items(self.db, path, preview=True)
        self.assertEqual(self.count('mes_item_master'), 0)
        update_items(self.db, path)
        with connect(self.db) as conn:
            row = conn.execute('SELECT item_type,item_category,receipt_warehouse,issue_warehouse,raw_json FROM mes_item_master').fetchone()
            self.assertEqual(row[:4], ('부재료', '구매품', '입고창고', '출고창고'))
            self.assertEqual(json.loads(row[4])['도번'], 'DWG001')
            self.assertEqual(item_status(conn, 'UNKNOWN'), '등록 확인 필요')
        path = self.item_file([['OTHER', '다른품목', '부품', '구매품', '사용', '', '', '', '']])
        update_items(self.db, path)
        self.assertEqual(self.count('mes_item_master'), 2)

    def test_inactive_master_purges_bom_and_reimport_stays_filtered(self):
        self.files()
        self.update()
        path = self.item_file([['0002', '자품명', '부품', '구매품', '미사용', '', '', '', '']])
        report = update_items(self.db, path, preview=True)
        self.assertEqual(report['bom_rows_to_remove'], 1)
        self.assertEqual(self.count('mes_bom'), 1)
        update_items(self.db, path)
        self.assertEqual(self.count('mes_bom'), 0)
        self.assertEqual(self.count('mes_bom_versions'), 2)
        self.update()
        self.assertEqual(self.count('mes_bom'), 0)
        path = self.item_file([['0002', '자품명', '부품', '구매品', '使用', '', '', '', '']])
        with self.assertRaises(ValueError):
            update_items(self.db, path)
        with connect(self.db) as conn:
            self.assertEqual(item_status(conn, '0002'), '미사용')
        path = self.item_file([['0002', '자품명', '부품', '구매품', '사용', '', '', '', '']])
        update_items(self.db, path)
        self.assertEqual(self.count('mes_bom'), 0)
        self.update()
        self.assertEqual(self.count('mes_bom'), 1)

    def test_inactive_parent_and_duplicate_master_atomic(self):
        self.files()
        self.update()
        item = ['001-A', '모품명', '제품', '제조품', '미사용', '', '', '', '']
        with self.assertRaisesRegex(ValueError, '중복'):
            update_items(self.db, self.item_file([item, item]))
        self.assertEqual(self.count('mes_bom'), 1)
        update_items(self.db, self.item_file([item]))
        self.assertEqual(self.count('mes_routes'), 0)
        self.assertEqual(self.count('mes_bom'), 0)
        self.update()
        self.assertEqual(self.count('mes_routes'), 0)

    def test_roundtrip_idempotent_and_leading_zero(self):
        self.files()
        self.update()
        self.update()
        self.assertEqual(self.count('mes_bom'), 1)
        with connect(self.db) as conn:
            row = conn.execute('SELECT parent_code,child_code,consumption_qty FROM mes_bom').fetchone()
        self.assertEqual(row, ('001-A', '0002', '0.25'))

    def test_part_parsing_history_and_previous_revision(self):
        self.assertEqual(parse_part('A-123456A-OP1'), ('A-123456', 'A', 1, 'OP1', '정상'))
        self.assertEqual(parse_part('AB123456C'), ('AB123456', 'C', 3, '', '정상'))
        self.assertEqual(parse_part('BAD')[-1], '확인 필요')
        parent = 'AB123456A-OP1'
        self.files([self.r(parent)], [self.b(parent, 'A-654321B')])
        self.update()
        bad = self.b(parent, 'A-654321B')
        bad[7] = ''
        self.files([self.r(parent)], [bad])
        summary, issues = self.update()
        self.assertEqual(summary['bom_saved'], 0)
        self.assertIn('미사용 자품목', issues[0][-1])
        with connect(self.db) as conn:
            self.assertEqual(conn.execute('SELECT model_code,revision,option_code FROM mes_parts WHERE part_code=?',
                                          (parent,)).fetchone(), ('AB123456', 'A', 'OP1'))
            history = previous_bom_versions(conn, 'AB123456B-OP1')
            self.assertEqual(len(history), 2)
            self.assertEqual(json.loads(history[0][4]), [])
            self.assertEqual(json.loads(history[1][4])[0]['child_code'], 'A-654321B')
            self.assertEqual(previous_bom_versions(conn, 'AB123456B-OP2'), [])
        self.update(preview=True)
        self.assertEqual(self.count('mes_bom_versions'), 2)

    def test_filtered_child_not_registered_and_exclusion_history(self):
        bad = self.b(child='AB999999A')
        bad[7] = ''
        self.files(bom=[bad])
        self.update()
        with connect(self.db) as conn:
            self.assertEqual(conn.execute("SELECT COUNT(*) FROM mes_parts WHERE part_code='AB999999A'").fetchone()[0], 0)
        self.files()
        self.update()
        set_exclusion(self.db, '0002', '부자재')
        with connect(self.db) as conn:
            snapshots = conn.execute('SELECT bom_json FROM mes_bom_versions ORDER BY id DESC LIMIT 2').fetchall()
            self.assertEqual(json.loads(snapshots[0][0]), [])
            self.assertEqual(len(json.loads(snapshots[1][0])), 1)

    def test_inactive_and_blank_fields_remove_existing(self):
        self.files()
        self.update()
        self.files(routes=[self.r(status='미사용')])
        summary, _ = self.update()
        self.assertEqual(self.count('mes_routes'), 0)
        self.assertEqual(self.count('mes_bom'), 0)
        self.assertEqual(summary['bom_filtered'], 1)
        for column in (1, 2, 4, 6, 7):
            bad = self.b()
            bad[column] = ''
            self.files(bom=[bad])
            self.update()
            self.assertEqual(self.count('mes_bom'), 0)

    def test_partial_preserves_other_parent_full_removes_it(self):
        self.files([self.r(), self.r('OTHER')], [self.b(), self.b('OTHER')])
        self.update()
        self.files(bom=[])
        self.update()
        self.assertEqual(self.count('mes_bom'), 1)
        self.assertEqual(self.count('mes_routes'), 2)
        self.update(mode='full')
        self.assertEqual(self.count('mes_bom'), 0)
        self.assertEqual(self.count('mes_routes'), 1)

    def test_exclusion_survives_updates_and_removal_needs_reimport(self):
        self.files()
        self.update()
        set_exclusion(self.db, '0002', '부자재')
        self.assertEqual(self.count('mes_bom'), 0)
        self.update(mode='full')
        self.assertEqual(self.count('mes_bom'), 0)
        self.assertEqual(self.count('mes_excluded_parts'), 1)
        set_exclusion(self.db, '0002', remove=True)
        self.update()
        self.assertEqual(self.count('mes_bom'), 1)

    def test_invalid_import_and_preview_preserve_data(self):
        self.files()
        self.update()
        self.files(routes=[self.r(status='미사용')])
        self.update(preview=True)
        self.assertEqual(self.count('mes_bom'), 1)
        self.assertEqual(self.count('import_runs'), 1)
        self.files(bom=[self.b('UNKNOWN')])
        with self.assertRaises(ValueError):
            self.update()
        self.assertEqual(self.count('mes_bom'), 1)
        self.assertEqual(self.count('import_runs'), 1)

    def test_missing_parent_display_and_mixed_routes(self):
        missing = self.r()
        missing[1] = ''
        self.files(routes=[missing])
        self.update()
        self.assertEqual(self.count('mes_routes'), 0)
        self.assertEqual(self.count('mes_bom'), 0)
        inactive = self.r(status='미사용')
        inactive[2:4] = ['용접', 'R02']
        unknown = self.b(child='X')
        unknown[2] = '연결미확인'
        bad = self.b(child='Y')
        bad[2] = 'R02'
        self.files([self.r(), inactive], [self.b(), unknown, bad])
        self.update()
        self.assertEqual(self.count('mes_bom'), 1)

    def test_fk_join_reject_wrong_parent_and_cascade(self):
        self.files()
        self.update()
        with connect(self.db) as conn:
            joined = conn.execute('SELECT b.child_code,r.route_code FROM mes_bom b '
                                  'JOIN mes_routes r ON (b.parent_code,b.route_type,b.route_code) '
                                  '= (r.parent_code,r.route_type,r.route_code)').fetchall()
            self.assertEqual(joined, [('0002', 'P01')])
            with self.assertRaises(sqlite3.IntegrityError):
                conn.execute("UPDATE mes_bom SET parent_code='WRONG'")
            conn.execute('DELETE FROM mes_routes')
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM mes_bom').fetchone()[0], 0)

    def test_ambiguous_or_unknown_routes_are_not_linked(self):
        other = self.r()
        other[2:4] = ['대체경로', 'P02']
        self.files([self.r(), other])
        summary, _ = self.update()
        self.assertEqual(summary['bom_saved'], 1)
        exact = self.b()
        exact[2] = 'P02'
        exact[4] = 'OTHER_PROCESS'
        self.files([self.r(), other], [exact])
        self.update()
        with connect(self.db) as conn:
            self.assertEqual(conn.execute('SELECT route_code FROM mes_bom').fetchone()[0], 'P02')
        exact[2] = 'UNKNOWN'
        self.files(bom=[exact])
        self.update()
        self.assertEqual(self.count('mes_bom'), 0)

    def test_duplicate_representative_rejected_existing_data_preserved(self):
        self.files()
        self.update()
        duplicate = self.r()
        duplicate[3] = 'NEW_ROUTE'
        self.files([self.r(), duplicate])
        with self.assertRaisesRegex(ValueError, '대표경로가 중복'):
            self.update()
        self.assertEqual(self.count('mes_bom'), 1)
        with connect(self.db) as conn:
            with self.assertRaises(sqlite3.IntegrityError):
                conn.execute("INSERT INTO mes_routes SELECT parent_code,parent_name,route_type,"
                             "'NEW_ROUTE',receipt_warehouse,use_status,import_id,source_sheet,source_row FROM mes_routes")

    def test_representative_new_file_replaces_existing(self):
        self.files()
        self.update()
        new_route, new_bom = self.r(), self.b()
        new_route[3] = new_bom[2] = 'NEW_ROUTE'
        self.files([new_route], [new_bom])
        self.update()
        with connect(self.db) as conn:
            self.assertEqual(conn.execute('SELECT route_code FROM mes_routes').fetchall(), [('NEW_ROUTE',)])
            self.assertEqual(conn.execute('SELECT route_code,process_code FROM mes_bom').fetchall(), [('NEW_ROUTE', 'PROCESS10')])

    def test_old_schema_migration_preserves_rows(self):
        self.files()
        self.update()
        with connect(self.db) as conn:
            conn.execute('CREATE TABLE legacy AS SELECT id,' + ','.join(
                ['parent_code', 'parent_name', 'route_name', 'process_order', 'process_code',
                 'child_sequence', 'child_code', 'child_name', 'shared_flag', 'consumption_qty',
                 'consumption_unit', 'issue_warehouse', 'main_material_flag', 'over_issue_ratio',
                 'child_type', 'loss_rate', 'import_id', 'source_sheet', 'source_row']) + ' FROM mes_bom')
            conn.execute('DROP TABLE mes_bom')
            conn.execute('ALTER TABLE legacy RENAME TO mes_bom')
        with connect(self.db) as conn:
            self.assertEqual(conn.execute('SELECT child_code,route_code FROM mes_bom').fetchone(), ('0002', 'P01'))
            self.assertEqual(conn.execute('PRAGMA foreign_key_check').fetchall(), [])


if __name__ == '__main__':
    unittest.main()
