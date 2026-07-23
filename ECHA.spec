# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['echa.py'],
    pathex=[],
    binaries=[],
    datas=[('database.db', '.')],
    hiddenimports=[],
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
        'pygments',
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
