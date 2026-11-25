"""Remember per-user DB locations without creating a settings file."""

try:
    import winreg
except ImportError:  # Allow model/tests to run on non-Windows platforms.
    winreg = None


REGISTRY_KEY = r'Software\MESBomEditor'


def load_db_path(name, default):
    if winreg is not None:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, REGISTRY_KEY) as key:
                value, kind = winreg.QueryValueEx(key, name)
            if kind == winreg.REG_SZ and isinstance(value, str) and value.strip() and '\x00' not in value:
                # 이전 기본 DB 경로를 저장한 경우 이동된 기본 DB를 사용합니다.
                from pathlib import Path
                saved = Path(value.strip())
                current = Path(default)
                if (name in ('MES_DB', 'ERP_DB') and current.parent.name == 'DB'
                        and saved == current.parent.parent / current.name
                        and not saved.exists() and current.is_file()):
                    return str(current)
                return value.strip()
        except OSError:
            pass
    return str(default)


def save_db_path(name, path):
    path = str(path).strip()
    if winreg is None or not path or '\x00' in path:
        return False
    try:
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, REGISTRY_KEY, 0, winreg.KEY_SET_VALUE) as key:
            winreg.SetValueEx(key, name, 0, winreg.REG_SZ, path)
        return True
    except OSError:
        return False
