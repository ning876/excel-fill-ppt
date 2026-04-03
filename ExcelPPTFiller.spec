# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['excel_ppt_filler.py'],
    pathex=['\\DLLs', '\\Lib', '\\Lib\\site-packages\\win32\\lib', '\\Lib\\site-packages\\win32comext\\axscript'],
    binaries=[],
    datas=[],
    hiddenimports=['openpyxl', 'pptx', 'PIL', 'win32com', 'win32api', 'win32gui', 'win32con', 'tkinter'],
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
    name='ExcelPPTFiller',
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
