# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

BUILD_EDITION = os.environ.get("BUILD_EDITION", "lite").lower()
datas = []
if os.path.isdir("tesseract_portable"):
    datas.append(("tesseract_portable", "tesseract_portable"))
if os.path.isdir("tessdata"):
    datas.append(("tessdata", "tessdata"))
hiddenimports = ["pytesseract", "PIL", "PIL.Image", "PIL.ImageOps"]
if BUILD_EDITION == "full":
    try:
        datas += collect_data_files("easyocr")
        hiddenimports += collect_submodules("easyocr")
    except ImportError:
        pass
    try:
        datas += collect_data_files("paddleocr")
        hiddenimports += collect_submodules("paddleocr")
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
    pyz, 
    a.scripts, 
    [], 
    exclude_binaries=True,
    name="VSTARORC", 
    debug=False, 
    strip=False, 
    upx=True,
    console=False,
)

coll = COLLECT(
    exe, 
    a.binaries, 
    a.zipfiles, 
    a.datas,
    strip=False, 
    upx=True, 
    name="VSTARORC",
)
