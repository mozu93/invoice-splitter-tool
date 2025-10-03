# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['separateinvoice.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('請求書テンプレート_修正版.xlsx', '.'),
    ],
    hiddenimports=[
        'pandas',
        'openpyxl',
        'lxml',
        'lxml.etree',
        'lxml._elementpath',
        'tkinter',
        'threading',
        'datetime',
        'win32com.client',
        'reportlab.pdfgen',
        'reportlab.lib.pagesizes',
        'reportlab.pdfbase',
        'reportlab.pdfbase.cidfonts',
        'invoice_splitter_gui_v3',
        'format_preserving_excel',
        'multi_month_invoice',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='請求書分割ツール',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,  # GUIアプリケーションなのでコンソールを非表示
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='請求書分割ツール',
)
