# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller 打包配置：营销库迁移核对工具
========================================
目标：生成单文件 exe，目标机（Win7 32 位）无需安装 Python、
      无需安装 VC++ 运行库、无需 UCRT。

关键点：
  1. binaries 里显式带上 UCRT 全家桶（Win7 系统没有 api-ms-win-crt-*.dll）
  2. 排除 numpy/pandas 等被 openpyxl 探测到就会引入的大包
  3. 数据文件不打进 exe（放外面方便用户替换），只打程序
"""
import os
import sys

DEP = os.path.dirname(os.path.abspath(SPEC))
PYDIR = sys.prefix

# ---- Win7 上必须自带的 C 运行库 ----
ucrt_names = [
    "api-ms-win-crt-conio-l1-1-0.dll",
    "api-ms-win-crt-convert-l1-1-0.dll",
    "api-ms-win-crt-environment-l1-1-0.dll",
    "api-ms-win-crt-filesystem-l1-1-0.dll",
    "api-ms-win-crt-heap-l1-1-0.dll",
    "api-ms-win-crt-locale-l1-1-0.dll",
    "api-ms-win-crt-math-l1-1-0.dll",
    "api-ms-win-crt-multibyte-l1-1-0.dll",
    "api-ms-win-crt-private-l1-1-0.dll",
    "api-ms-win-crt-process-l1-1-0.dll",
    "api-ms-win-crt-runtime-l1-1-0.dll",
    "api-ms-win-crt-stdio-l1-1-0.dll",
    "api-ms-win-crt-string-l1-1-0.dll",
    "api-ms-win-crt-time-l1-1-0.dll",
    "api-ms-win-crt-utility-l1-1-0.dll",
    "ucrtbase.dll",
    "vcruntime140.dll",
]

SYSTEM_ROOT = os.environ.get("SystemRoot", r"C:\Windows")
search_dirs = [PYDIR, os.path.join(PYDIR, "DLLs"),
               os.path.join(SYSTEM_ROOT, "SysWOW64")]
# 仅在 32 位 Windows 上才把 System32 当作同架构来源，否则会打进 64 位 DLL
if sys.maxsize <= 2 ** 32:
    search_dirs.append(os.path.join(SYSTEM_ROOT, "System32"))

critical = {"ucrtbase.dll", "vcruntime140.dll"}
binary_specs = []
missing = []
for name in ucrt_names:
    src = None
    for base in search_dirs:
        cand = os.path.join(base, name)
        if os.path.isfile(cand):
            src = cand
            break
    if src:
        binary_specs.append((src, "."))
    else:
        missing.append(name)

if missing:
    fatal = [n for n in missing if n in critical]
    if fatal:
        raise SystemExit(
            "打包中止：以下关键运行库在 Python 目录与系统目录中均未找到，"
            "缺它们会导致 Win7 上无法启动：\n  " + "\n  ".join(fatal)
        )
    print("[警告] 以下运行库未找到，未打入 exe（Win7 上可能缺失，请确认目标机情况）：\n  "
          + "\n  ".join(missing))

# 第三方包清理：这些包的 import 会被 openpyxl 触发，但实际用不到
excludes = [
    "numpy", "pandas", "scipy", "matplotlib",
    "PIL", "lxml", "IPython", "pytest",
    "tkinter", "unittest", "pydoc", "doctest",
    "test", "distutils", "setuptools", "pip",
]

a = Analysis(
    [os.path.join(DEP, "app_entry.py")],
    pathex=[DEP],
    binaries=binary_specs,
    datas=[],
    hiddenimports=["openpyxl", "bootstrap", "rules", "analyze", "build_report",
                   "check_env", "run"],
    hookspath=[],
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="营销库迁移核对工具",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
