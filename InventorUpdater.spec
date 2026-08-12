# -*- mode: python ; coding: utf-8 -*-

from PyInstaller.utils.hooks import collect_all, collect_submodules

datas = []
binaries = []
hiddenimports = [
    "app",
    "app_logging",
    "report_output",
    "report_ui",
    "inventor_rebuild",
    "openpyxl",
    "win32com.client",
    "pythoncom",
    "pywintypes",
    
]

packages = [
    "win32com",
    "pythoncom",
    "pywintypes",
    "win32api",
    "win32con",
    "win32timezone",
    "openpyxl",
    "numpy",
    "tkinter",
    "matplotlib",
]

for pkg in packages:
    try:
        d, b, h = collect_all(pkg)
        datas += d
        binaries += b
        hiddenimports += h
    except Exception:
        try:
            hiddenimports += collect_submodules(pkg)
        except Exception:
            pass

hiddenimports = sorted(set(hiddenimports))

a = Analysis(
    ["bootstrap.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["IPython", "jupyter", "matplotlib", "pandas"],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="InventorUpdater",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
)
