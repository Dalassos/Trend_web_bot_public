# -*- mode: python ; coding: utf-8 -*-

import os


a = Analysis(
    ['C:\\Users\\fdoskas\\OneDrive - University of Edinburgh\\Tools\\Python\\BEMS tools\\Trend\\Trend Web Interface Bot\\public-dist\\trend_web_bot.py'],
    pathex=[],
    binaries=[('msedgedriver.exe', '.')],
    datas=[(os.path.join(SPECPATH, 'json_dat'), 'json_dat')],
    hiddenimports=[
        'pandas', 'openpyxl', 'msoffcrypto', 'msoffcrypto.format.ooxml',
        'olefile', 'bs4', 'lxml', 'requests', 'selenium', 'tkinter',
        'json', 're', 'os', 'sys', 'datetime', 'time',
        'selenium.webdriver.edge.options',
        'selenium.webdriver.edge.remote_connection',
        'selenium.webdriver.edge.service',
        'selenium.webdriver.edge.webdriver',
    ],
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
    name='trend_web_bot',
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
)
