# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = [('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\lib\\tcl8', 'tcl8'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\lib\\tk8.6', 'tk8.6')]
binaries = [('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\libexpat.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\DLLs\\pyexpat.pyd', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\DLLs\\_tkinter.pyd', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\tcl86t.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\tk86t.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\DLLs\\_ctypes.pyd', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\ffi.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\libcrypto-3-x64.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\libssl-3-x64.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\zlib.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\LIBBZ2.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\liblzma.dll', '.'), ('C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin\\sqlite3.dll', '.')]
hiddenimports = []
tmp_ret = collect_all('ttkbootstrap')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['D:/Cropwat/rainbefore/rainbefore.py'],
    pathex=['C:\\Users\\phatw\\.conda\\envs\\dist_env\\DLLs', 'C:\\Users\\phatw\\.conda\\envs\\dist_env\\Library\\bin'],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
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
    name='Antecedent Rainfall Calculator v2.5.2',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['D:\\Cropwat\\rainbefore\\exe_output\\_app_icon.ico'],
)
