# -*- mode: python ; coding: utf-8 -*-
"""Cross-platform PyInstaller spec for CrizacSheetSync (Windows, macOS, Linux)."""

import sys
from pathlib import Path
from PyInstaller.utils.hooks import collect_all

project_dir = Path(SPECPATH).resolve()

datas = [
    (str(project_dir / "filters.example.json"), "."),
]

sa_file = project_dir / "credentials" / "service_account.json"
if sa_file.exists():
    datas.append((str(sa_file), "credentials"))

binaries = []
hiddenimports = [
    "openpyxl",
    "requests",
    "rsa",
    "pyasn1",
]

pw_datas, pw_binaries, pw_hidden = collect_all("playwright")
datas += pw_datas
binaries += pw_binaries
hiddenimports += pw_hidden

a = Analysis(
    [str(project_dir / "main.py")],
    pathex=[str(project_dir)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "PySide6.QtWebEngine",
        "PySide6.QtWebEngineCore",
        "PySide6.QtWebEngineWidgets",
        "PySide6.QtWebEngineQuick",
        "PySide6.QtPdf",
        "PySide6.QtPdfWidgets",
        "PySide6.Qt3DCore",
        "PySide6.Qt3DRender",
        "PySide6.QtQuick",
        "PySide6.QtQml",
        "cryptography",
        "tkinter",
    ],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="CrizacSheetSync",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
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
    upx=False,
    upx_exclude=[],
    name="CrizacSheetSync",
)

if sys.platform == "darwin":
    app = BUNDLE(
        coll,
        name="CrizacSheetSync.app",
        icon=None,
        bundle_identifier="com.ffoverseas.crizacsheetsync",
    )
