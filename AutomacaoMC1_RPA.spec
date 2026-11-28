# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_submodules
from PyInstaller.utils.hooks import collect_all

datas = [
    ('AutomacaoMC1_V10_26_5_2_RPA.py', '.'),
    ('hotpatch_engine.py', '.'),
    ('ia_supervisor.py', '.'),
]
for optional_asset in ('assets/Fundo_RPA.png', 'assets/Icone_RPA.ico'):
    if os.path.isfile(optional_asset):
        datas.append((optional_asset, '.'))

binaries = []
hiddenimports = ['pythoncom', 'pywintypes', 'win32timezone', 'hotpatch_engine', 'ia_supervisor', 'win32ui', 'PIL.ImageWin']
hiddenimports += collect_submodules('pywinauto')
tmp_ret = collect_all('playwright')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('customtkinter')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('packaging')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('darkdetect')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['AutomacaoMC1_V10_26_5_2_RPA.py'],
    pathex=[],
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

icon_path = ['assets/Icone_RPA.ico'] if os.path.isfile('assets/Icone_RPA.ico') else []

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='AutomacaoMC1_RPA',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=icon_path,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='AutomacaoMC1_RPA',
)
