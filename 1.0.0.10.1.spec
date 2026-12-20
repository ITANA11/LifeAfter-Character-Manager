# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

# ONNX Runtime 需要动态库与子模块，交给官方 hook 收集，避免打包后导入失败
ort_datas, ort_binaries, ort_hiddenimports = collect_all('onnxruntime')

# 仅保留推理所需模块，剔除训练/量化/转换工具，避免带入 scipy、sympy 等大依赖
_ORT_SKIP = ('onnxruntime.tools', 'onnxruntime.transformers',
             'onnxruntime.quantization', 'onnxruntime.training')
ort_hiddenimports = [m for m in ort_hiddenimports if not m.startswith(_ORT_SKIP)]

a = Analysis(
    ['1.0.0.10.1.py'],
    pathex=[],
    binaries=ort_binaries,
    datas=[
        ('webui/index.html', 'webui'),
        ('webui/app.js', 'webui'),
        ('webui/style.css', 'webui'),
        ('webui/tutorial.html', 'webui'),
        ('webui/assets/tutorial', 'webui/assets/tutorial'),
        ('models/ch_PP-OCRv5_rec_mobile.onnx', 'models'),
        ('models/ppocr_keys_v1.txt', 'models'),
        ('1.0.0.9.81.py', '.'),
        ('_splash.py', '.'),
        ('app_icon.ico', '.'),
        ('default_config.json', '.'),
    ] + ort_datas,
    hiddenimports=[
        # 旧版模块以数据文件形式动态加载，静态分析看不到其中的导入，需显式声明
        'sqlite3', 'sqlite3.dbapi2', 'urllib.request', 'calendar', 'csv',
        'ctypes', 'traceback', 'webbrowser', 'subprocess', 'shutil',
        'threading', 'queue', 'logging', 'logging.handlers', 'datetime',
        'PIL', 'PIL.Image', 'PIL.ImageDraw', 'PIL.ImageFont', 'PIL.ImageTk',
        'tkinter', 'tkinter.ttk', 'tkinter.messagebox', 'tkinter.filedialog',
        'tkinter.simpledialog', 'tkinter.colorchooser', 'tkinter.font',
        'tkinter.scrolledtext',
        'cv2', 'keyboard', 'numpy', 'pyautogui',
        'pygetwindow', 'pystray', 'requests',
        'win32api', 'win32com', 'win32com.client', 'win32con',
        'win32gui', 'win32process',
        'webview.platforms.edgechromium', 'webview.platforms.winforms',
    ] + ort_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'PyQt5', 'PyQt6', 'PySide2', 'PySide6',
        'matplotlib', 'pandas', 'IPython', 'notebook', 'jupyter',
        'scipy', 'sympy', 'onnxruntime.tools', 'onnxruntime.transformers',
        'onnxruntime.quantization', 'onnxruntime.training',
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
    name='1.0.0.10.11',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['app_icon.ico'],
    # 不再让 exe 清单强制提权，避免开机自启动时弹 UAC / 被安全软件拦截；
    # 需要调整管理员权限的游戏窗口时，在界面里点「以管理员身份重启」
    uac_admin=False,
)
