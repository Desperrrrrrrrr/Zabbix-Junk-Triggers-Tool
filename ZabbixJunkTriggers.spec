# -*- mode: python ; coding: utf-8 -*-
import os
import sys
# Имя exe с версией из основного скрипта (cwd = каталог сборки, т.к. build_exe.bat делает cd в него)
_spec_dir = os.getcwd()
if _spec_dir not in sys.path:
    sys.path.insert(0, _spec_dir)
from zabbix_junk_triggers_tool import APP_VERSION
exe_name = 'ZabbixJunkTriggers_' + APP_VERSION

a = Analysis(
    ['zabbix_junk_triggers_tool.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=["openpyxl", "openpyxl.cell._writer"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name=exe_name,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
