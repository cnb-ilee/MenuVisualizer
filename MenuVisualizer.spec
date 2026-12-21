# -*- mode: python ; coding: utf-8 -*-
"""
MenuVisualizer.spec
===================
PyInstaller build specification for POS Menu Visualizer & Audit Tool.

Produces a standalone single-file Windows executable (.exe) optimized
for compact file size and native WebView2 desktop window rendering.
"""

import sys
import os

block_cipher = None

added_files = [
    ('src/menu_visualizer/app/templates', 'menu_visualizer/app/templates'),
    ('src/menu_visualizer/app/static', 'menu_visualizer/app/static'),
    ('configs', 'configs'),
    ('reference/Clover_POS_Export.xlsx', 'reference'),
    ('reference/Kwick_POS_Export.xlsx', 'reference'),
    # Made-up test menus, used only by the --samples / --demo mode
    ('tests/fixtures/Clover_Test_Menu.xlsx', 'tests/fixtures'),
    ('tests/fixtures/Kwick_Test_Menu.xlsx', 'tests/fixtures'),
]

hidden_imports = [
    'clr',
    'clr_loader',
    'pythonnet',
    'webview',
    'webview.platforms.winforms',
    'jinja2',
    'werkzeug',
    'openpyxl',
    'pandas',
    'numpy',
]

# Exclude unnecessary heavy packages and testing suites to keep .exe size compact
excluded_modules = [
    'tkinter',
    'matplotlib',
    'scipy',
    'IPython',
    'jupyter',
    'notebook',
    'pytest',
    'unittest',
    'pandas.tests',
    'numpy.tests',
    'openpyxl.tests',
    'sqlite3',
]

a = Analysis(
    ['src/menu_visualizer/main.py'],
    pathex=['src'],
    binaries=[],
    datas=added_files,
    hiddenimports=hidden_imports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excluded_modules,
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(
    a.pure,
    a.zipped_data,
    cipher=block_cipher,
)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='MenuVisualizer',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,  # UPX is disabled by default to avoid false-positive antivirus detection
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,  # Desktop GUI window mode (suppresses background command prompt)
    icon='src/menu_visualizer/app/static/img/app_icon.ico',
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
