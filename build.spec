# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller 打包配置文件 — 采购SKU价格合理性比价系统
默认生成单文件 EXE：dist\\采购价格合理性比价系统.exe
设置环境变量 BUILD_MODE=onedir 可切换为便携目录模式（冷启动更快）。
"""

import os
from pathlib import Path
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

ROOT_DIR = Path(SPECPATH).resolve()
SRC_DIR = ROOT_DIR / "src"
ASSETS_DIR = ROOT_DIR / "assets"
ICON_PATH = ASSETS_DIR / "app_icon.ico"

BUILD_MODE = os.environ.get("BUILD_MODE", "onefile").strip().lower()
APP_NAME = "采购价格合理性比价系统"

# 收集必需数据文件：
# 1. python-docx 内置的 XML 模板文件（docx/templates），缺失会导致导出 Word 报错
# 2. certifi 的 SSL 根证书（cacert.pem），确保打包后 HTTPS 请求正常
datas = []
datas += collect_data_files("docx")
datas += collect_data_files("certifi")
if ASSETS_DIR.exists():
    datas.append((str(ASSETS_DIR), "assets"))

# 收集隐式导入，防止动态导入模块在 frozen 环境中缺失
hiddenimports = [
    "PySide6.QtCore",
    "PySide6.QtGui",
    "PySide6.QtWidgets",
    "PySide6.QtSvg",
    "openpyxl",
    "openpyxl.cell._writer",
    "openpyxl.styles",
    "openpyxl.chart",
    "et_xmlfile",
    "docx",
    "docx.oxml",
    "docx.shared",
    "httpx",
    "httpcore",
    "h11",
    "anyio",
    "certifi",
    "idna",
    "sniffio",
    "bs4",
    "bs4.builder._lxml",
    "bs4.builder._htmlparser",
    "lxml",
    "lxml.etree",
    "lxml._elementpath",
]
hiddenimports += collect_submodules("src")

# 排除无需打包的体积大户，显著缩减 EXE 体积并提升启动速度
excludes = [
    "tkinter",
    "_tkinter",
    "unittest",
    "pytest",
    "_pytest",
    "numpy",
    "pandas",
    "scipy",
    "matplotlib",
    "IPython",
    "jupyter",
    "notebook",
    "PySide6.QtWebEngine",
    "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets",
    "PySide6.Qt3DCore",
    "PySide6.Qt3DRender",
    "PySide6.Qt3DInput",
    "PySide6.Qt3DLogic",
    "PySide6.Qt3DExtras",
    "PySide6.Qt3DAnimation",
    "PySide6.QtMultimedia",
    "PySide6.QtMultimediaWidgets",
    "PySide6.QtQml",
    "PySide6.QtQuick",
    "PySide6.QtQuickWidgets",
    "PySide6.QtQuick3D",
    "PySide6.QtCharts",
    "PySide6.QtDataVisualization",
    "PySide6.QtBluetooth",
    "PySide6.QtNfc",
    "PySide6.QtPositioning",
    "PySide6.QtLocation",
    "PySide6.QtSensors",
    "PySide6.QtSerialPort",
    "PySide6.QtSql",
    "PySide6.QtTest",
    "PySide6.QtWebSockets",
    "PySide6.QtPdf",
    "PySide6.QtPdfWidgets",
    "PySide6.QtDesigner",
    "PySide6.QtHelp",
    "PySide6.QtOpenGL",
    "PySide6.QtOpenGLWidgets",
]

block_cipher = None

a = Analysis(
    [str(SRC_DIR / "main.py")],
    pathex=[str(ROOT_DIR)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

icon_file = str(ICON_PATH) if ICON_PATH.exists() else None

if BUILD_MODE == "onedir":
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name=APP_NAME,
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
        icon=icon_file,
    )
    coll = COLLECT(
        exe,
        a.binaries,
        a.zipfiles,
        a.datas,
        strip=False,
        upx=False,
        upx_exclude=[],
        name=APP_NAME,
    )
else:
    exe = EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.zipfiles,
        a.datas,
        [],
        name=APP_NAME,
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
        icon=icon_file,
    )
