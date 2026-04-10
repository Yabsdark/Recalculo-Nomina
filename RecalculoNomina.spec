# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files

datas = [('TABLA.xlsx', '.'), ('Libro2.xlsx', '.'), ('src/view/70-2_7.py', 'src/view'), ('Calculo_Nomina.xlsx', '.'), ('C:\\Users\\Conalep2\\Documents\\Python programas\\Aud\\Recalculo Nomina\\.venv\\Lib\\site-packages\\flet_desktop\\app', 'flet_desktop/app')]
datas += collect_data_files('flet')
datas += collect_data_files('flet_core')
datas += collect_data_files('flet_runtime')


a = Analysis(
    ['src\\entry_flet.py'],
    pathex=['src'],
    binaries=[],
    datas=datas,
    hiddenimports=['fitz', 'pymupdf', 'pdfplumber', 'pandas', 'numpy', 'openpyxl', 'xlsxwriter', 'flet'],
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
    name='RecalculoNomina',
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
