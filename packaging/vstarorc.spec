# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

datas = []
hiddenimports = ["google.generativeai", "openai", "PIL", "openpyxl", "tkinter"]

try:
    datas += collect_data_files("google")
except ImportError:
    pass

a = Analysis(
    ["../src/main.py"], 
    pathex=["../src"], 
    binaries=[], 
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["matplotlib", "scipy", "pandas", "notebook", "IPython", "PyQt5", "PySide6", "wx"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,  # Xuất dạng thư mục để chạy nhanh
    name="VSTARORC", debug=False, strip=False, upx=True, console=False,
)

coll = COLLECT(
    exe, a.binaries, a.zipfiles, a.datas,
    strip=False, upx=True, name="VSTARORC",
)
