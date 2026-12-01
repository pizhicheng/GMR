# -*- mode: python ; coding: utf-8 -*-
import os

block_cipher = None

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[('gmr_core/web', 'gmr_core/web'), ('config', 'config')],
    hiddenimports=['openpyxl', 'openpyxl.styles', 'openpyxl.cell'],
    hookspath=[],
    runtime_hooks=[],
    excludes=["tkinter", 'matplotlib', 'numpy', 'pandas', 'PyQt5', 'PySide2'],
    cipher=block_cipher,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True, name='GMR', debug=False,
    bootloader_ignore_signals=False, strip=False, upx=True, upx_exclude=[],
    runtime_tmpdir=None, console=True, disable_windowed_traceback=False,
)
coll = COLLECT(
    exe, a.binaries, a.zipfiles, a.datas,
    strip=False, upx=True, upx_exclude=[], name='GMR',
)
