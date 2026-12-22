# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all
import glob, os

datas = [
    ('clock.ico', '.'),
    ('cnt_logo.png', '.'),
    ('cnt_logo_white.png', '.'),
    ('assets/splash_game_art_640.jpg', 'assets'),
    ('assets/splash_game_art.jpg', 'assets'),
    ('assets/fonts/DB Airy Std*.ttf', 'assets/fonts'),
    ('assets/fonts/Prompt-*.ttf', 'assets/fonts'),
    ('assets/fonts/IBMPlexSansThai-Regular.ttf', 'assets/fonts'),
]
binaries = []
hiddenimports = [
    'windnd',
    'requests',
    'urllib3',
    'time_rules',
    'excel_engine',
    'leave_processor',
    'period_engine',
    'guided_wizard',
    'cntiweb_sync',
    'cntiweb_dialog',
    'xlrd',
    'fluent_ui',
    'auto_updater',
]
excludes = [
    'scipy', 'numba', 'llvmlite', 'torch', 'torchvision', 'torchaudio',
    'matplotlib', 'sklearn', 'scikit-learn', 'sympy', 'cv2',
    'IPython', 'jupyter', 'notebook', 'ipykernel', 'ipywidgets', 'nbformat',
    'pytest', 'pyarrow', 'sqlalchemy', 'pydantic', 'pydantic_core',
    'Pythonwin', 'pywin', 'win32ui', 'PyQt5', 'PyQt6', 'PySide2', 'PySide6',
    'botocore', 'boto3', 'grpc', 'grpcio',
]
tmp_ret = collect_all('customtkinter')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]

# รวบรวม Visual C++ Runtime และ UCRT DLLs ทั้งหมด เพื่อป้องกันปัญหาบนเครื่องลูกข่ายที่ไม่มี VC++ Redistributable
system32 = os.path.join(os.environ.get('SystemRoot', r'C:\Windows'), 'System32')
for pat in ['vcruntime140*.dll', 'msvcp140*.dll', 'vcomp140*.dll', 'concrt140*.dll', 'ucrtbase.dll']:
    for f in glob.glob(os.path.join(system32, pat)):
        binaries.append((f, '.'))

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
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
    name='LeaveAutomation',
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
    icon=['clock.ico'],
)
