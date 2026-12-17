# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files

datas = [('hla.png', '.'), ('PDFTools.ico', '.')]
# optional: tkinterdnd2 (Reserve für Drag & Drop) bringt tkdnd als Datendateien mit
try:
    datas += collect_data_files('tkinterdnd2')
except Exception:
    pass

a = Analysis(
    ['PDFTools.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=['pdftools_core', 'updater'],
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
    name='PDF-Tools',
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
    icon=['PDFTools.ico'],
)
