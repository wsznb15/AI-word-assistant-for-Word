# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 单文件打包配置。

构建命令（在项目根目录）：
    .venv\\Scripts\\python.exe -m PyInstaller --clean --noconfirm paper_assistant.spec

也可以直接运行：
    .venv\\Scripts\\python.exe build_exe.py

打包为 Windows GUI 程序（console=False），config.ini 与 data/ 会写入 exe
所在目录，而不是写入 PyInstaller 的临时解压目录。
"""

from PyInstaller.utils.hooks import collect_submodules, copy_metadata

# anthropic 内部有较多按需导入的模块，显式收集，避免打包后点击 AI 才报错。
hiddenimports = collect_submodules("anthropic")

# anthropic 运行时会通过 importlib.metadata 读取自身版本；PyInstaller
# 默认不一定携带 dist-info，因此显式复制。
datas = copy_metadata("anthropic")

# pywin32 / Word COM 的惰性导入模块。
hiddenimports += [
    "win32com",
    "win32com.client",
    "win32com.client.dynamic",
    "pythoncom",
    "pywintypes",
    "win32timezone",
]

a = Analysis(
    ["main.py"],
    pathex=[],
    binaries=[],
    datas=datas
    + [
        ("assets/paper_assistant.ico", "assets"),
    ],
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "pytest",
        "tests",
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
    name="论文实时写作助手",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    uac_admin=False,
    uac_uiaccess=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=["assets/paper_assistant.ico"],
    version="packaging/version_info.txt",
)
