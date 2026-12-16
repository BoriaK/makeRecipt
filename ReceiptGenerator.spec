# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.win32.versioninfo import (
    VSVersionInfo, FixedFileInfo, StringFileInfo, StringTable, StringStruct,
    VarFileInfo, VarStruct,
)

_ns = {}
exec(open('version.py', encoding='utf-8').read(), _ns)
_ver = _ns['__version__']
_tuple = tuple(int(p) for p in _ver.split('.')) + (0,) * (4 - len(_ver.split('.')))

version_info = VSVersionInfo(
    ffi=FixedFileInfo(filevers=_tuple, prodvers=_tuple),
    kids=[
        StringFileInfo([StringTable('040904B0', [
            StringStruct('FileDescription', 'Receipt Generator'),
            StringStruct('ProductName', 'Receipt Generator'),
            StringStruct('FileVersion', _ver),
            StringStruct('ProductVersion', _ver),
            StringStruct('OriginalFilename', f'ReceiptGenerator_v{_ver}.exe'),
        ])]),
        VarFileInfo([VarStruct('Translation', [1033, 1200])]),
    ],
)


a = Analysis(
    ['gui.py'],
    pathex=[],
    binaries=[],
    datas=[('assets', 'assets')],
    hiddenimports=['win32timezone'],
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
    name=f'ReceiptGenerator_v{_ver}',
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
    icon='assets/app.ico',
    version=version_info,
)
