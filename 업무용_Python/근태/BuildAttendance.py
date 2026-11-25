"""개발 PC에서 실행: python BuildAttendance.py"""
import importlib.util
from pathlib import Path
import shutil
import sys


if __name__ == '__main__':
    if importlib.util.find_spec('PyInstaller') is None:
        executable = shutil.which('pyinstaller')
        if executable:
            packages = Path(executable).resolve().parent.parent / 'Lib' / 'site-packages'
            if packages.is_dir():
                sys.path.append(str(packages))
    from PyInstaller.__main__ import run
    import os
    os.chdir(Path(__file__).resolve().parent)
    run(['--noconfirm', 'AttendanceApp.spec'])
