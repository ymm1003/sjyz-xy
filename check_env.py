# -*- coding: utf-8 -*-
"""
环境自检与引导（跨平台）
================================
职责：检查运行环境是否满足要求；缺失时给出明确的安装指引。
被 run.py 调用，也可单独执行：python check_env.py

不写死任何绝对路径，不依赖 py 启动器。
"""
import os
import platform
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bootstrap  # noqa: F401  —— 统一控制台编码与 sys.path 隔离

REQUIRED_PYTHON = (3, 8)          # 最低 Python 版本
REQUIRED = [
    # (import 名, pip 名, 最低版本, 用途)
    ("openpyxl", "openpyxl", "3.0.0", "读写 Excel 报告"),
]

OK = "  [OK]   "
NO = "  [缺失] "


def py_ver():
    return f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}"


def check_python():
    ok = sys.version_info[:2] >= REQUIRED_PYTHON
    print(f"{OK if ok else NO}Python {py_ver()}（需 >= {REQUIRED_PYTHON[0]}.{REQUIRED_PYTHON[1]}）")
    return ok


def check_deps():
    """返回缺失依赖的 pip 名列表"""
    import importlib

    missing = []
    for mod, pipname, minver, use in REQUIRED:
        try:
            m = importlib.import_module(mod)
            v = getattr(m, "__version__", "unknown")
            print(f"{OK}{mod} {v}（{use}）")
        except ImportError:
            print(f"{NO}{mod}（{use}）")
            missing.append((pipname, minver))
    return missing


def check_data(data_dir):
    """检查数据文件是否齐全"""
    files = [
        "tables_full.csv", "columns_full.csv", "indexes_full.csv",
        "sequences_full.csv", "synonyms_full.csv", "table_cnt_1104.csv",
        "营销迁移表清单.xlsx",
    ]
    miss = []
    for f in files:
        p = os.path.join(data_dir, f)
        if os.path.exists(p):
            print(f"{OK}{f}  {os.path.getsize(p):,} 字节")
        else:
            print(f"{NO}{f}")
            miss.append(f)
    return miss


def pip_hint(pkgs):
    """按平台给出 pip 安装命令"""
    names = " ".join(f'"{p}>={v}"' for p, v in pkgs)
    lines = [f"    {sys.executable} -m pip install {names}"]
    return "\n".join(lines)




# ------------------------------------------------------------
# 解释器优选：当前解释器缺依赖时，找一个装了依赖的
# 用 Python 实现（正则+subprocess），比批处理可靠得多
# ------------------------------------------------------------
def _candidate_interpreters():
    """枚举可能的 Python 解释器路径（去重、排除自身）"""
    import shutil
    import subprocess as sp

    me = os.path.normcase(os.path.abspath(sys.executable))
    out = []

    def add(p_):
        if not p_:
            return
        try:
            p_ = p_.strip().strip('"')
            if not p_ or os.path.normcase(os.path.abspath(p_)) == me:
                return
            if os.path.isfile(p_) and p_ not in out:
                out.append(p_)
        except Exception:
            pass

    # 1) py 启动器列出的所有已装版本
    py = shutil.which("py")
    if py:
        for flag in ("-0p", "--list-paths"):
            try:
                r = sp.run([py, flag], capture_output=True, text=True,
                           timeout=15, errors="replace")
            except Exception:
                continue
            for line in (r.stdout or "").splitlines():
                # 形如: " -V:3.13 *        E:\\Program Files\\Python313\\python.exe"
                s = line.strip()
                if s.upper().startswith("-V:"):
                    parts = s.split(None, 2)
                    s = parts[2] if len(parts) >= 3 else ""
                s = s.replace("*", " ").strip()
                # 兼容双反斜杠转义
                while "\\\\" in s:
                    s = s.replace("\\\\", "\\")
                if s.lower().endswith(("python.exe", "python")):
                    add(s)
            if out:
                break

    # 2) PATH 中的名字
    for name in ("python", "python3", "python3.13", "python3.12", "python3.11"):
        add(shutil.which(name))

    # 3) 常见安装目录（仅用环境变量，不写死盘符）
    for env in ("LOCALAPPDATA", "ProgramFiles", "ProgramFiles(x86)", "ProgramW6432"):
        base = os.environ.get(env)
        if not base:
            continue
        for root in (os.path.join(base, "Programs", "Python"), base):
            if not os.path.isdir(root):
                continue
            try:
                for d in sorted(os.listdir(root), reverse=True):
                    if d.upper().startswith("PYTHON3"):
                        add(os.path.join(root, d, "python.exe"))
            except Exception:
                pass
    return out


def find_interpreter_with_deps():
    """返回一个已装全部依赖的解释器路径；没有则 None"""
    import subprocess as sp

    try:
        import openpyxl  # noqa: F401
        return None
    except ImportError:
        pass

    for cand in _candidate_interpreters():
        try:
            r = sp.run([cand, "-c",
                        "import sys,openpyxl;"
                        "sys.exit(0 if sys.version_info[:2] >= (3,8) else 1)"],
                       capture_output=True, timeout=20)
            if r.returncode == 0:
                return cand
        except Exception:
            continue
    return None


def main(verbose=True):
    if verbose:
        print("=" * 56)
        print(" 环境自检")
        print("=" * 56)
        print(f"  操作系统 : {platform.system()} {platform.release()}")
        print(f"  Python   : {sys.executable}")
        print(f"  工作目录 : {os.getcwd()}")
        print()

    ok_py = check_python()
    missing = check_deps()

    if not ok_py or missing:
        print()
        print("-" * 56)
        print(" 环境不满足要求，请按以下方式处理：")
        print("-" * 56)
        if not ok_py:
            print(f"  · Python 版本过低，请安装 {REQUIRED_PYTHON[0]}.{REQUIRED_PYTHON[1]} 或更高版本")
            print("    下载地址：https://www.python.org/downloads/")
            print("    安装时务必勾选 Add Python to PATH")
        if missing:
            print("  · 缺少依赖库，请执行：")
            print(pip_hint(missing))
            print()
            print("    （若提示 pip 不存在，先执行：python -m ensurepip --upgrade）")

            # 顺带看看本机有没有其他解释器已经装好依赖，有就直接给出路径
            alt = find_interpreter_with_deps()
            if alt:
                print()
                print("  · 本机已有一个装好依赖的解释器，也可直接用它：")
                print(f'      "{alt}" deploy\\run.py')
        return False

    return True


if __name__ == "__main__":
    sys.exit(0 if main() else 1)
