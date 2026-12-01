# -*- mode: python ; coding: utf-8 -*-
"""便携版（onedir）打包配置。

与 gmr.spec 的差别只在 Windows 分支：不打包成单文件，而是
dist/GMR/ 目录（GMR.exe + 依赖），**启动时不需要解压到 %TEMP%**。

为什么需要它：单文件 exe 每次启动都要把自己解压到临时目录，在装了
安全软件 / 临时目录被策略限制的机器上会被拦掉，表现为"双击没反应"。
onedir 没有这个动作，最稳；代价是一个文件夹而不是一个文件。

    python -m PyInstaller gmr-portable.spec --noconfirm --clean
    → dist/GMR/GMR.exe
"""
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

exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,
    name='GMR',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
    disable_windowed_traceback=False,
)
coll = COLLECT(
    exe, a.binaries, a.zipfiles, a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='GMR',
)

if sys.platform == 'darwin':
    app = BUNDLE(
        coll, name='GMR.app', icon=None,
        bundle_identifier='com.pizhicheng.gmr',
        info_plist={
            'CFBundleName': 'GMR',
            'CFBundleDisplayName': 'GMR 供需管理',
            'CFBundleShortVersionString': '1.2.0',
            'CFBundleVersion': '1.2.0',
            'NSHighResolutionCapable': True,
            'LSMinimumSystemVersion': '10.13',
            'LSApplicationCategoryType': 'public.app-category.productivity',
        },
    )
