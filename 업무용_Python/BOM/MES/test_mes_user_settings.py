
# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

import unittest
from unittest.mock import MagicMock, patch

import MESUserSettings as settings


class SettingsTests(unittest.TestCase):
    def test_mes_and_erp_paths_survive_separate_reads_without_files(self):
        values = {}
        registry = MagicMock()
        registry.REG_SZ = 1
        registry.SetValueEx.side_effect = lambda key, name, reserved, kind, value: values.update({name: (value, kind)})
        registry.QueryValueEx.side_effect = lambda key, name: values[name]
        mes = r'\\example-server\share\MES\mes_bom.db'
        erp = r'D:\기준정보\erp_parts.db'
        with patch.object(settings, 'winreg', registry):
            self.assertTrue(settings.save_db_path('MES_DB', mes))
            self.assertTrue(settings.save_db_path('ERP_DB', erp))
            self.assertEqual(settings.load_db_path('MES_DB', 'default.db'), mes)
            self.assertEqual(settings.load_db_path('ERP_DB', 'default.db'), erp)

    def test_missing_settings_and_denied_writes_do_not_prevent_start(self):
        registry = MagicMock()
        registry.OpenKey.side_effect = FileNotFoundError()
        registry.CreateKeyEx.side_effect = PermissionError()
        with patch.object(settings, 'winreg', registry):
            self.assertEqual(settings.load_db_path('MES_DB', 'default.db'), 'default.db')
            self.assertFalse(settings.save_db_path('MES_DB', 'new.db'))

    def test_empty_path_does_not_overwrite_previous_location(self):
        registry = MagicMock()
        with patch.object(settings, 'winreg', registry):
            self.assertFalse(settings.save_db_path('MES_DB', '  '))
        registry.CreateKeyEx.assert_not_called()

    def test_corrupt_value_falls_back_to_default(self):
        registry = MagicMock()
        registry.REG_SZ = 1
        registry.QueryValueEx.return_value = (123, 4)
        with patch.object(settings, 'winreg', registry):
            self.assertEqual(settings.load_db_path('MES_DB', 'default.db'), 'default.db')


if __name__ == '__main__':
    unittest.main()
