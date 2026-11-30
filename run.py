# -*- coding: utf-8 -*-
"""
统一入口（跨平台）
================================
用法：
    python run.py            全流程：自检 → 分析 → 生成报告
    python run.py --check    只做环境自检
    python run.py --analyze  只跑分析
    python run.py --report   只生成报告

不写死任何绝对路径：所有路径都相对本文件所在目录解析。
不依赖 py 启动器、不依赖 shell 语法。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bootstrap  # noqa: F401  —— 统一控制台编码与 sys.path 隔离

import time
import subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE) if os.path.basename(HERE) == "deploy" else HERE


def hr(ch="=", n=56):
    print(ch * n)


def banner(text):
    print()
    hr()
    print(f"  {text}")
    hr()


def step_no(i, total, text):
    print()
    print(f"[{i}/{total}] {text}")
    print("-" * 56)


def _run_inprocess(module_name):
    """在同一进程内执行模块（打包成 exe 后必须走这条路）。

    返回 True/False 表示已执行的结果；None 表示该模块不可用，调用方回退。
    兼容两种模块形态：
      · 定义了 main()  —— 直接调用
      · 顶层直执行脚本 —— 用 runpy 执行（analyze.py / build_report.py 属此类）
    """
    import importlib.util
    import runpy

    # 用 find_spec 探测模块是否存在——不要真的 import，
    # 否则顶层直执行的脚本（analyze/build_report）会被跑一遍再跑一遍。
    try:
        spec = importlib.util.find_spec(module_name)
    except (ImportError, ValueError):
        return None
    if spec is None:
        return None

    import importlib
    loader = spec.loader
    # 判断是否"有 main() 的模块"：只有先 import 才知道，这类模块 import 是安全的
    # （check_env / rules / bootstrap 都是纯定义，不会产生副作用）
    is_script_module = module_name in ("analyze", "build_report")
    if not is_script_module:
        mod = importlib.import_module(module_name)
        if hasattr(mod, "main"):
            t0 = time.time()
            try:
                rc = mod.main()
                print(f"  耗时 {time.time() - t0:.1f}s  退出码 {rc if rc is not None else 0}")
                return (rc or 0) == 0
            except SystemExit as e:
                code = e.code or 0
                print(f"  耗时 {time.time() - t0:.1f}s  退出码 {code}")
                return code == 0
            except Exception:
                import traceback
                traceback.print_exc()
                return False

    # 顶层直执行脚本：用 runpy 跑顶层代码
    t0 = time.time()
    saved_argv = list(sys.argv)
    saved_path = list(sys.path)
    try:
        sys.argv = [spec.origin or module_name]
        runpy.run_module(module_name, run_name="__main__", alter_sys=True)
        print(f"  耗时 {time.time() - t0:.1f}s  退出码 0")
        return True
    except SystemExit as e:
        code = e.code or 0
        print(f"  耗时 {time.time() - t0:.1f}s  退出码 {code}")
        return code == 0
    except Exception:
        import traceback
        traceback.print_exc()
        return False
    finally:
        sys.argv = saved_argv
        sys.path[:] = saved_path


def run_script(name):
    """运行分析/渲染步骤，返回 (成功?, 输出)。

    顺序：优先进程内调用（exe 打包后没有 .py 文件可用），
    失败再退回子进程（源码运行时的隔离执行）。
    """
    module_name = name[:-3] if name.endswith(".py") else name

    # --- 打包模式：只能进程内执行 ---
    if getattr(sys, "frozen", False):
        ok = _run_inprocess(module_name)
        if ok is None:
            return False, f"程序内未找到模块：{module_name}"
        return ok, ""

    # --- 源码模式：优先子进程（隔离性好，崩溃不影响主流程） ---
    path = os.path.join(HERE, name)
    if not os.path.exists(path):
        ok = _run_inprocess(module_name)
        if ok is None:
            return False, f"找不到脚本：{name}"
        return ok, ""

    t0 = time.time()
    r = subprocess.run([sys.executable, path], cwd=ROOT,
                       capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    dur = time.time() - t0
    out = (r.stdout or "") + (r.stderr or "")
    print(out.strip() if out.strip() else "(无输出)")
    print(f"  耗时 {dur:.1f}s  退出码 {r.returncode}")
    return r.returncode == 0, out


def main():
    args = sys.argv[1:]
    banner("营销库迁移核对报告 - 生成工具")
    print(f"  Python   : {sys.version.split()[0]}")
    print(f"  程序目录 : {ROOT}")

    # --- 环境自检 ---
    sys.path.insert(0, HERE)
    import check_env

    step_no(1, 3, "环境自检")
    if not check_env.main(verbose=False):
        print()
        hr("!")
        print("  环境不满足要求，已中止。按上面的提示安装后重跑即可。")
        hr("!")
        return 2

    if "--check" in args:
        print()
        print("环境检查通过。")
        return 0

    # --- 数据文件检查 ---
    print()
    print("数据文件：")
    data_dir = os.path.join(ROOT, "doc")
    print(f"  目录 {data_dir}")
    miss = check_env.check_data(data_dir)
    if miss:
        print()
        hr("!")
        print("  缺少数据文件，已中止。请把这些文件放到程序目录的 doc 下：")
        for f in miss:
            print(f"    · {f}")
        hr("!")
        return 2

    total = 3
    # --- 分析 ---
    if "--report" not in args:
        step_no(2, total, "分析数据 → result.json")
        ok, _ = run_script("analyze.py")
        if not ok:
            print()
            hr("!")
            print("  分析失败，已中止。报告未生成，原文件未被改动。")
            hr("!")
            return 2

    # --- 生成报告 ---
    if "--analyze" not in args:
        step_no(3, total, "生成 Excel 报告")
        ok, _ = run_script("build_report.py")
        if not ok:
            print()
            hr("!")
            print("  生成失败。若提示 PermissionError，请先关闭正在打开的 Excel 文件。")
            hr("!")
            return 2

    banner("完成")
    out = os.path.join(ROOT, "营销库迁移核对报告.xlsx")
    if os.path.exists(out):
        print(f"  报告文件：{out}")
        print(f"  文件大小：{os.path.getsize(out):,} 字节")
    print()
    return 0


if __name__ == "__main__":
    sys.exit(main())
