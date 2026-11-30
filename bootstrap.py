# -*- coding: utf-8 -*-
"""
运行环境引导（被其他脚本 import）
================================
解决两个在老旧 Windows（如中文版 Win7）上必现的问题：

1. 控制台编码：Win7 中文版控制台默认 GBK，直接 print 中文会抛
   UnicodeEncodeError 并中断程序。这里统一把 stdout/stderr 设为 UTF-8。

2. 外部 PYTHONPATH 污染：某些环境会把别的解释器的 site-packages
   塞进 PYTHONPATH（例如不兼容的 numpy），导致 import 失败。
   这里把不属于本解释器的注入路径从 sys.path 中剔除。

用法（必须在导入第三方库之前调用）：
    import bootstrap  # noqa: F401   —— 导入即生效
"""
import os
import sys


def fix_console_encoding():
    try:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        else:
            import io
            sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8",
                                          errors="replace", line_buffering=True)
            sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8",
                                          errors="replace", line_buffering=True)
    except Exception:
        pass


def isolate_sys_path():
    keep = []
    prefix = os.path.normcase(os.path.abspath(sys.prefix))
    exe_dir = os.path.normcase(os.path.dirname(os.path.abspath(sys.executable)))
    injected = set()
    for p_ in os.environ.get("PYTHONPATH", "").split(os.pathsep):
        if p_:
            try:
                injected.add(os.path.normcase(os.path.abspath(p_)))
            except Exception:
                pass
    for p_ in sys.path:
        if not p_:
            keep.append(p_)
            continue
        try:
            ap = os.path.normcase(os.path.abspath(p_))
        except Exception:
            keep.append(p_)
            continue
        if ap in injected and not ap.startswith(prefix) and not ap.startswith(exe_dir):
            continue
        keep.append(p_)
    sys.path[:] = keep


def app_dir():
    """返回"程序所在目录"——数据文件与报告输出都在这里。

    三种运行形态：
      · PyInstaller 单文件 exe  → exe 所在目录（不是 _MEIPASS 临时目录）
      · 源码从 deploy/ 运行     → deploy 的上一级
      · 源码从项目根运行        → 项目根
    """
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    here = os.path.dirname(os.path.abspath(__file__))
    if os.path.basename(here) == "deploy":
        return os.path.dirname(here)
    return here


def data_dir():
    """返回"数据文件目录"——程序所在目录下的 doc/。

    原始 CSV 与《营销迁移表清单.xlsx》都放这里，换批次时整体替换该目录即可。
    """
    return os.path.join(app_dir(), "doc")


fix_console_encoding()
isolate_sys_path()
