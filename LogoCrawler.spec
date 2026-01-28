# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['logo_crawler_gui.py'],
    pathex=[],
    binaries=[],
    datas=[('基煜基金介绍通用版PPT模版v2025年8月.pptx', '.')],
    hiddenimports=['PIL._tkinter_finder', 'pptx', 'cv2', 'numpy'],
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
    name='LogoCrawler',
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
    icon='NONE',
)
