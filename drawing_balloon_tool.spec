# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller 稳定打包配置（Windows）
说明：
1. 采用 onedir（目录版）而非 onefile，启动更快、不反复解压临时目录、闪退率显著更低。
2. 关闭 UPX 压缩（upx=False），避免 PyMuPDF / Pillow / ONNXRuntime DLL 损坏与杀毒软件误报。
3. 自动收集 pymupdf / openpyxl / PIL 资源；若环境已安装 rapidocr_onnxruntime 也会自动打包。
"""

import importlib.util
from PyInstaller.utils.hooks import collect_all, collect_submodules

datas = [
    ("app_icon.ico", "."),
    ("app_icon.png", "."),
]
binaries = []
hiddenimports = [
    "tkinter",
    "tkinter.ttk",
    "tkinter.filedialog",
    "tkinter.messagebox",
    "tkinter.colorchooser",
    "fitz",
    "pymupdf",
    "openpyxl",
    "openpyxl.styles",
    "openpyxl.utils",
    "openpyxl.worksheet.datavalidation",
    "PIL",
    "PIL.Image",
    "PIL.ImageTk",
    "PIL.ImageEnhance",
    "PIL.ImageFilter",
    "requests",
    "ctypes",
    "faulthandler",
    "multiprocessing",
]

for pkg in ("pymupdf", "openpyxl", "PIL"):
    try:
        d, b, h = collect_all(pkg)
        datas += d
        binaries += b
        hiddenimports += h
    except Exception:
        pass

if importlib.util.find_spec("rapidocr_onnxruntime") is not None:
    try:
        d, b, h = collect_all("rapidocr_onnxruntime")
        datas += d
        binaries += b
        hiddenimports += h
    except Exception:
        pass
    try:
        hiddenimports += collect_submodules("onnxruntime")
    except Exception:
        pass

a = Analysis(
    ["drawing_balloon_tool.py"],
    pathex=["."],
    binaries=binaries,
    datas=datas,
    hiddenimports=list(dict.fromkeys(hiddenimports)),
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["matplotlib", "scipy", "pandas", "pytest", "IPython", "jupyter"],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PDF图纸气泡标注工具",
    icon="app_icon.ico",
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
    name="PDF图纸气泡标注工具",
)
