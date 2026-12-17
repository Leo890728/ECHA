# -*- mode: python ; coding: utf-8 -*-
#
# 產出兩個獨立執行檔，共用同一個 %LOCALAPPDATA%\ECHA\database.db：
#   dist\ECHA-CLI.exe —— 命令列（echa.py），不含 Textual
#   dist\ECHA-GUI.exe —— 全螢幕介面（gui.py），雙擊即開

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

# Textual 的 .tcss 樣式與 widget 都是延後載入的，靜態分析抓不到。
textual_datas = collect_data_files('textual')
textual_hiddenimports = (
    collect_submodules('textual.widgets')
    + collect_submodules('textual.app')
)

common_excludes = [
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
]


def build(script, name, datas, hiddenimports, excludes):
    a = Analysis(
        [script],
        pathex=[],
        binaries=[],
        datas=[('database.db', '.')] + datas,
        hiddenimports=hiddenimports,
        hookspath=[],
        hooksconfig={},
        runtime_hooks=[],
        excludes=common_excludes + excludes,
        noarchive=False,
        optimize=0,
    )
    pyz = PYZ(a.pure)
    return EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.datas,
        [],
        name=name,
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        upx_exclude=[],
        runtime_tmpdir=None,
        # Textual 介面畫在主控台裡，GUI 版也必須保留主控台視窗。
        console=True,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
    )


cli_exe = build('echa.py', 'ECHA-CLI', [], [], ['textual', 'rich'])
gui_exe = build('gui.py', 'ECHA-GUI', textual_datas, textual_hiddenimports, [])
