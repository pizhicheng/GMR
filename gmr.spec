# -*- mode: python ; coding: utf-8 -*-
import sys

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[('gmr_core/web', 'gmr_core/web'), ('config', 'config')],
    hiddenimports=['openpyxl', 'openpyxl.styles', 'openpyxl.cell',
                   'gmr_core.demo', 'tkinter', 'tkinter.filedialog'],
    hookspath=[],
    runtime_hooks=[],
    excludes=['matplotlib', 'numpy', 'pandas', 'PyQt5', 'PySide6'],
)
pyz = PYZ(a.pure, a.zipped_data)

if sys.platform == 'darwin':
    # macOS：COLLECT + BUNDLE -> dist/GMR.app（双击即用，无需解压/放文件）
    exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name='GMR',
              debug=False, bootloader_ignore_signals=False, strip=False,
              upx=False, console=False, disable_windowed_traceback=False)
    coll = COLLECT(exe, a.binaries, a.zipfiles, a.datas, strip=False,
                   upx=False, upx_exclude=[], name='GMR')
    app = BUNDLE(
        coll, name='GMR.app', icon=None,
        bundle_identifier='com.pizhicheng.gmr',
        info_plist={
            'CFBundleName': 'GMR',
            'CFBundleDisplayName': 'GMR 供需管理',
            'CFBundleShortVersionString': '1.0.0',
            'CFBundleVersion': '1.0.0',
            'NSHighResolutionCapable': True,
            'LSMinimumSystemVersion': '10.13',
            'LSApplicationCategoryType': 'public.app-category.productivity',
        },
    )
else:
    # Windows：单文件 exe，双击即用
    exe = EXE(pyz, a.scripts, a.binaries, a.zipfiles, a.datas, [],
              name='GMR', debug=False, bootloader_ignore_signals=False,
              strip=False, upx=True, upx_exclude=[], runtime_tmpdir=None,
              console=True, disable_windowed_traceback=False)
