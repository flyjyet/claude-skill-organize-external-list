# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files

# assets 不打包进 _MEIPASS，而是放在 exe 同级目录（见 defaults.py frozen 路径逻辑）
# 只打包 src 目录和 ttkbootstrap 数据文件
datas = [('src', 'src')]
datas += collect_data_files('ttkbootstrap')


a = Analysis(
    ['src\\run.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=['ttkbootstrap', 'openpyxl', 'xlrd', 'tkinter.messagebox', 'tkinter.filedialog'],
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
    [],
    exclude_binaries=True,
    name='AI下单清单整理',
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
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='AI下单清单整理',
)
