# -*- mode: python ; coding: utf-8 -*-

"""輕量化單一執行檔 (onefile) PyInstaller 打包設定。"""

EXCLUDED_MODULES = [
    # 科學運算與非必要大型第三方套件
    'numpy', 'pandas', 'matplotlib', 'scipy', 'numba', 'llvmlite',
    'lxml', 'PIL', 'Pillow', 'tkinter', 'tcl', 'tk', '_tkinter',
    'cryptography', 'OpenSSL', 'IPython', 'jupyter', 'notebook',
    'pytest', 'unittest', 'pydoc', 'doctest', 'xmlrpc', 'pdb',
    'setuptools', 'pkg_resources', 'distutils', 'pydantic',
    'fontTools', 'cv2', 'torch', 'sklearn', 'sympy', 'sqlalchemy',
    'requests', 'urllib3', 'aiohttp', 'tornado', 'zmq', 'babel', 'pytz',
    'win32com', 'pythoncom', 'pywintypes',
    # 未使用的 PySide6 子模組
    'PySide6.QtWebEngine', 'PySide6.QtWebEngineCore', 'PySide6.QtWebEngineWidgets',
    'PySide6.QtQml', 'PySide6.QtQuick', 'PySide6.QtQuickWidgets',
    'PySide6.Qt3DCore', 'PySide6.Qt3DRender', 'PySide6.QtMultimedia',
    'PySide6.QtMultimediaWidgets', 'PySide6.QtPdf', 'PySide6.QtPdfWidgets',
    'PySide6.QtCharts', 'PySide6.QtDesigner', 'PySide6.QtSql',
    'PySide6.QtSvg', 'PySide6.QtSvgWidgets', 'PySide6.QtTest',
    'PySide6.QtNetwork', 'PySide6.QtOpenGL', 'PySide6.QtOpenGLWidgets',
    'PySide6.QtPrintSupport', 'PySide6.QtXml', 'PySide6.QtDBus',
    'PySide6.QtBluetooth', 'PySide6.QtNfc', 'PySide6.QtPositioning',
    'PySide6.QtSensors', 'PySide6.QtSerialPort', 'PySide6.QtWebChannel',
    'PySide6.QtWebSockets', 'PySide6.QtSpatialAudio', 'PySide6.QtStateMachine',
    'PySide6.QtTextToSpeech',
]

# 需要過濾掉的大型非必要 Qt 動態連結庫
EXCLUDED_BINARY_PATTERNS = (
    'opengl32sw.dll',
    'd3dcompiler_47.dll',
    'qt6network',
    'qt6qml',
    'qt6quick',
    'qt6pdf',
    'qt6svg',
    'qt6opengl',
    'qt6virtualkeyboard',
    'qt6shadertools',
    'qt6web',
    'qt6multimedia',
    'qt6sql',
    'qt6printsupport',
    'qt6xml',
    'qsvgicon',
    'qsvg',
    'qpdf',
    'qwebp',
    'qtiff',
    'qgif',
    'qwbmp',
)

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDED_MODULES,
    noarchive=False,
    optimize=2,
)

# 過濾非必要二進位檔案
a.binaries = [
    b for b in a.binaries
    if not any(pat in b[0].lower() for pat in EXCLUDED_BINARY_PATTERNS)
]

# 過濾非必要 Qt 多語系翻譯檔（僅保留繁體中文）
a.datas = [
    d for d in a.datas
    if not (
        'translations' in d[0].lower()
        and 'zh_tw' not in d[0].lower()
    )
]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='pdf-assembler',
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
)
