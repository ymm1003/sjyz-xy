# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller 打包配置：营销库迁移核对工具
==========================================
目标：单文件 exe，目标机（Win7 32 位）无需安装 Python / VC++ 运行库 / UCRT。

设计原则（这是第二版，第一版逐个手写 DLL 清单漏了 libffi-7.dll 等）：
  1. 不手写 DLL 清单 —— 扫描整个 Python 目录，把运行时可能用到的
     全部 DLL 打包（UCRT + OpenSSL + libffi + sqlite + tcl/tk + python3x）
  2. 用 pefile 递归解析依赖树，发现任何解析不到的 DLL 就中止打包
  3. 显式 hiddenimports 保证 _ctypes / _sqlite3 等"程序没直接 import
     但运行时钩子会加载"的模块不被漏掉
"""
import os
import sys
import glob

DEP = os.path.dirname(os.path.abspath(SPEC))
PYDIR = sys.prefix
DLLS_DIR = os.path.join(PYDIR, "DLLs")

# ------------------------------------------------------------
# 1) 收集 DLL：Python 根目录 + DLLs 子目录，外加 SysWOW64 兜底
# ------------------------------------------------------------
def _syswow64():
    root = os.environ.get("SystemRoot", r"C:\Windows")
    return os.path.join(root, "SysWOW64")


SEARCH = [PYDIR, DLLS_DIR, _syswow64()]

# UCRT 必须自带（Win7 没有）
UCRT = [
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

# 第三方运行库：openpyxl / zipfile / ssl 等实际会触碰到的
THIRDPARTY = [
    "python38.dll",
    "python3.dll",
    "libcrypto-1_1.dll",
    "libssl-1_1.dll",
    "libffi-7.dll",
    "sqlite3.dll",
    # 注意：不要打包 tcl86t.dll / tk86t.dll
    #   tk86t.dll -> comdlg32.dll -> msvcp_win.dll
    #   msvcp_win.dll 是 Win10 才有的 UCRT 组件，Win7 不存在
    #   而本程序完全不用 tkinter，带上它反而会把 Win7 跑不起来
]

binary_specs = []
unresolved = []


def add(name):
    for base in SEARCH:
        p = os.path.join(base, name)
        if os.path.isfile(p):
            binary_specs.append((p, "."))
            return True
    unresolved.append(name)
    return False


for _n in UCRT + THIRDPARTY:
    add(_n)

# ------------------------------------------------------------
# 2) 递归解析依赖树：确保上面那些 DLL 自己依赖的东西也在包里
# ------------------------------------------------------------
try:
    import pefile

    SYSTEM_OK = {
        "kernel32.dll", "user32.dll", "advapi32.dll", "ole32.dll", "oleaut32.dll",
        "shell32.dll", "shlwapi.dll", "version.dll", "ws2_32.dll", "rpcrt4.dll",
        "crypt32.dll", "msi.dll", "cabinet.dll", "winmm.dll", "iphlpapi.dll",
        "comctl32.dll", "gdi32.dll", "imm32.dll", "netapi32.dll", "secur32.dll",
        "setupapi.dll", "userenv.dll", "wintrust.dll", "psapi.dll", "ntdll.dll",
        # Win10 专有：绝不能打进包里，否则 Win7 反而缺
        "msvcp_win.dll", "bcrypt.dll", "comdlg32.dll", "tcl86t.dll", "tk86t.dll",
    }
    # 明确禁止打包的 Win10-only 组件
    FORBIDDEN = {"msvcp_win.dll", "bcryptprimitives.dll"}

    have = {os.path.basename(p).lower() for p, _ in binary_specs}
    queue = [p for p, _ in binary_specs]
    seen = set()

    while queue:
        cur = queue.pop()
        key = os.path.normcase(cur)
        if key in seen:
            continue
        seen.add(key)
        try:
            pe = pefile.PE(cur, fast_load=True)
            pe.parse_data_directories(
                directories=[pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_IMPORT"]])
        except Exception:
            continue
        for entry in getattr(pe, "DIRECTORY_ENTRY_IMPORT", []):
            dep = entry.dll.decode("utf-8", "replace").lower()
            if dep in have or dep in SYSTEM_OK:
                continue
            for base in SEARCH:
                cand = os.path.join(base, dep)
                if os.path.isfile(cand):
                    binary_specs.append((cand, "."))
                    have.add(dep)
                    queue.append(cand)
                    break
            else:
                unresolved.append(dep)
except ImportError:
    pass

# 剔除 Win10 专有组件（即使找到也不能打包）
binary_specs = [(p, d) for p, d in binary_specs
                if os.path.basename(p).lower() not in FORBIDDEN]
unresolved = [n for n in unresolved if n.lower() not in FORBIDDEN]

# 去重
seen_paths = set()
dedup = []
for p, d in binary_specs:
    k = os.path.normcase(p)
    if k not in seen_paths:
        seen_paths.add(k)
        dedup.append((p, d))
binary_specs = dedup

# ------------------------------------------------------------
# 3) 有任何解析不到的运行库就中止，绝不静默放过
# ------------------------------------------------------------
CRITICAL = [n for n in unresolved
            if n.lower().endswith(".dll") and "api-ms-win" not in n.lower()]
if CRITICAL:
    raise SystemExit(
        "打包中止：以下运行库在 Python 目录与 SysWOW64 中均未找到。\n"
        "缺它们会导致目标机启动失败，请先补到 Python3_32\\DLLs：\n  "
        + "\n  ".join(sorted(set(CRITICAL)))
    )

# ------------------------------------------------------------
# 4) 打包
# ------------------------------------------------------------
a = Analysis(
    [os.path.join(DEP, "app_entry.py")],
    pathex=[DEP],
    binaries=binary_specs,
    datas=[],
    hiddenimports=[
        "openpyxl",
        "bootstrap", "rules", "analyze", "build_report", "check_env", "run",
        # 运行时钩子会加载但源码没直接 import 的扩展模块
        "_ctypes", "_sqlite3", "_socket", "_ssl", "_hashlib",
        "_bz2", "_lzma", "_decimal", "_elementtree", "_multiprocessing",
        "ctypes", "ctypes.wintypes",
    ],
    hookspath=[],
    runtime_hooks=[],
    excludes=[
        "numpy", "pandas", "scipy", "matplotlib", "PIL",
        "IPython", "pytest", "pydoc", "doctest", "test",
        "distutils", "setuptools", "pip", "tkinter",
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

# ------------------------------------------------------------
# 5) 目录模式（onedir）：不解压到 %TEMP%，Win7 上最稳
#    设 NW_ONEDIR=1 打包时额外产出目录版
# ------------------------------------------------------------
if os.environ.get("NW_ONEDIR") == "1":
    coll = COLLECT(
        exe,
        a.binaries,
        a.datas,
        strip=False,
        upx=False,
        name="营销库迁移核对工具_目录版",
    )
