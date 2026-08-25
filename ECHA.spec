# -*- mode: python ; coding: utf-8 -*-

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

# Textual 的 .tcss 樣式與 widget 都是延後載入的，靜態分析抓不到。
textual_datas = collect_data_files('textual')
textual_hiddenimports = (
    collect_submodules('textual.widgets')
    + collect_submodules('textual.app')
)


a = Analysis(
    ['echa.py'],
    pathex=[],
    binaries=[],
    datas=[('database.db', '.')] + textual_datas,
    hiddenimports=textual_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'IPython',
        'jupyter_client',
        'jupyter_core',
        'matplotlib',
        'notebook',
        'psutil',
        'pytest',
        'scipy',
        'tkinter',
        'zmq',
    ],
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
    name='ECHA',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
