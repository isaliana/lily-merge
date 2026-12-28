# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec — 思佳财务咨询公司 · 报表合并工具.

--onedir rather than --onefile: onefile re-extracts the whole Qt runtime into a temp folder
on every launch, which costs several seconds each time. Lily double-clicks this daily, so the
startup cost matters more than the tidiness of a single file. The Inno Setup installer hides
the folder anyway.
"""

import os
import sys

ROOT = os.path.abspath(os.path.join(SPECPATH, ".."))
sys.path.insert(0, os.path.join(ROOT, "src"))

ASSETS = os.path.join(ROOT, "src", "sijia_merge", "ui", "assets")

# .ico is a Windows format; on macOS PyInstaller wants .icns, so only set it there.
ICON = os.path.join(ROOT, "build", "app.ico") if sys.platform == "win32" else None

# These drop the PySide6 *Python* wrappers we never import. They do NOT remove the corresponding
# Qt shared libraries: the PySide6 hook collects those as binary dependencies, so QtQuick / QtQml /
# QtPdf remain in the bundle (~19 MB of ~96 MB).
#
# That is deliberate. Filtering a.binaries would reclaim the space, but the QML stack backs Qt's
# platform input-method plugins — and Lily types Chinese into 核算单位. Breaking IME input to shave
# a few MB off a one-time download is the wrong trade, and it would fail on her machine, which is
# the one place we cannot debug. The installer compresses to roughly 40 MB regardless.
EXCLUDE_QT = [
    "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets", "PySide6.QtWebEngineQuick",
    "PySide6.QtQuick", "PySide6.QtQuick3D", "PySide6.QtQml", "PySide6.QtQuickWidgets",
    "PySide6.Qt3DCore", "PySide6.Qt3DRender", "PySide6.Qt3DAnimation", "PySide6.Qt3DExtras",
    "PySide6.QtCharts", "PySide6.QtDataVisualization", "PySide6.QtMultimedia",
    "PySide6.QtMultimediaWidgets", "PySide6.QtBluetooth", "PySide6.QtNfc",
    "PySide6.QtPositioning", "PySide6.QtLocation", "PySide6.QtSerialPort",
    "PySide6.QtSql", "PySide6.QtTest", "PySide6.QtHelp", "PySide6.QtDesigner",
    "PySide6.QtOpenGL", "PySide6.QtOpenGLWidgets", "PySide6.QtPdf", "PySide6.QtPdfWidgets",
    "PySide6.QtSpatialAudio", "PySide6.QtTextToSpeech", "PySide6.QtRemoteObjects",
    "PySide6.QtScxml", "PySide6.QtSensors", "PySide6.QtStateMachine", "PySide6.QtSvgWidgets",
]
EXCLUDE_OTHER = [
    "tkinter", "unittest", "pydoc_data", "numpy", "pandas", "matplotlib",
    "PIL", "setuptools", "pip", "pytest",
]

a = Analysis(
    [os.path.join(ROOT, "build", "entry.py")],
    pathex=[os.path.join(ROOT, "src")],
    binaries=[],
    datas=[(ASSETS, os.path.join("sijia_merge", "ui", "assets"))],
    hiddenimports=["xlrd", "xlwt", "xlutils", "xlutils.copy", "openpyxl"],
    hookspath=[],
    runtime_hooks=[],
    excludes=EXCLUDE_QT + EXCLUDE_OTHER,
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="SijiaMerge",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,                      # no console window behind the GUI
    disable_windowed_traceback=False,
    icon=ICON,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="SijiaMerge",
)
