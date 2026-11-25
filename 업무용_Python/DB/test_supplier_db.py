import sqlite3
from contextlib import closing
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from SupplierDb import load_suppliers, supplier_status, update_suppliers

import sys
from pathlib import Path as _Path
sys.path.append(str(_Path(__file__).resolve().parent.parent / 'BOM' / 'MES'))


class SupplierDbTests(unittest.TestCase):
    def test_actual_supplier_columns_and_blank_rows(self):
        import MESDbManager  # 로컬 Excel 라이브러리 경로 초기화
        from openpyxl import Workbook
        with tempfile.TemporaryDirectory() as folder:
            excel = Path(folder) / 'suppliers.xlsx'
            db = Path(folder) / 'erp_parts.db'
            book = Workbook()
            sheet = book.active
            sheet.append(['협력사 품목정보'])
            sheet.append(['품번(코드)[=품번]', '품명', '거래처명'])
            sheet.append(['AA000001A', '자재', '대표'])
            sheet.append(['AA000001A', '자재', '다른 거래처'])
            sheet.append(['BB000002A', '미지정', None])
            sheet.append([None, '합계', None])
            sheet.append([None, None, '누락 품번'])
            book.save(excel)
            book.close()
            result = update_suppliers(excel, db)
            self.assertEqual(load_suppliers(db), {'AA000001A': '대표'})
            self.assertEqual(result['duplicate_rows'], 1)
            self.assertEqual(result['skipped_rows'], 2)

    def test_replace_backup_and_preserve_erp(self):
        with tempfile.TemporaryDirectory() as folder:
            db = Path(folder) / 'erp_parts.db'
            with closing(sqlite3.connect(db)) as conn, conn:
                conn.execute('CREATE TABLE erp_parts(part_key TEXT)')
                conn.execute("INSERT INTO erp_parts VALUES('existing')")
            rows = [(['AA-000001A', 'First'], 'Sheet', 2),
                    (['AA000001A', 'Second'], 'Sheet', 3)]
            with patch('SupplierDb.read_supplier_rows', return_value=(rows, [])):
                preview = update_suppliers('source.xlsx', db, preview=True)
                self.assertEqual(preview['duplicate_rows'], 1)
                with closing(sqlite3.connect(db)) as conn:
                    self.assertIsNone(conn.execute("SELECT name FROM sqlite_master WHERE name='erp_suppliers'").fetchone())
                result = update_suppliers('source.xlsx', db)
            self.assertEqual(load_suppliers(db), {'AA000001A': 'First'})
            self.assertTrue(Path(result['backup']).is_file())
            rows = [(['BB000002A', 'New'], 'Sheet', 2)]
            with patch('SupplierDb.read_supplier_rows', return_value=(rows, [])):
                result = update_suppliers('new.xlsx', db)
            self.assertEqual(load_suppliers(db), {'BB000002A': 'New'})
            self.assertEqual(load_suppliers(result['backup']), {'AA000001A': 'First'})
            self.assertEqual(supplier_status(db)['last_import'][0], 'new.xlsx')
            with closing(sqlite3.connect(db)) as conn:
                self.assertEqual(conn.execute('SELECT * FROM erp_parts').fetchall(), [('existing',)])
            with patch('SupplierDb.read_supplier_rows', return_value=([(['CC000003A', ''], 'Sheet', 2)], [])):
                with self.assertRaises(ValueError):
                    update_suppliers('bad.xlsx', db)
            self.assertEqual(load_suppliers(db), {'BB000002A': 'New'})


if __name__ == '__main__':
    unittest.main()

