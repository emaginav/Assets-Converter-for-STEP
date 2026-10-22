# -*- mode: python ; coding: utf-8 -*-
#
# Builds Assets Converter for STEP into one file. Run build_exe.bat rather
# than this directly: it builds in a clean virtual environment.
#
# Windows-only: PyInstaller cannot build for another operating system, so a
# Windows exe comes from a Windows machine.
#
# Unlike STEP Content Studio's spec, Pillow is NOT excluded here: it is the
# whole point of this tool. AVIF support comes from Pillow itself (11.3+), so
# no plugin needs to be listed. Check a fresh build with
#     dist\Assets_Converter_for_STEP_v1.4.exe --self-test result.txt
# which converts one image of every format and writes PASS or FAIL.
#
# The exe name carries the version from version.py, so building a new
# version never overwrites the exe of an earlier one still in dist\.
#
# console=False: this is a normal window, not a server. Messages appear in
# the window itself.

import sys

sys.path.insert(0, SPECPATH)
from version import APP_VERSION

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    # The Lyreco logo in the window's header (app.App._logo).
    datas=[('assets/lyreco_logo_negative.png', 'assets')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # Never used, and big. They only get in when installed in the build
        # environment, which build_exe.bat avoids; this is a second line.
        'numpy', 'pandas', 'matplotlib', 'scipy',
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
    name=f'Assets_Converter_for_STEP_v{APP_VERSION}',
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
