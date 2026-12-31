# -*- mode: python ; coding: utf-8 -*-

# 多制式工具（LTE / WCDMA / GSM）。公共层与 LTE 版同源，制式命令由
# rat_drivers.py 提供；specs 下含 LTE/GSM/WCDMA 三套频段数据。

a = Analysis(
    ['cmw500_multirat_tool.py'],
    pathex=[],
    binaries=[],
    datas=[('specs', 'specs')],
    hiddenimports=['rat_drivers', 'chamber_driver', 'temp_comp'],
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
    name='CMW500_MultiRAT_Tool',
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
