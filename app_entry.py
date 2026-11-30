# -*- coding: utf-8 -*-
"""
打包入口（PyInstaller 用）
================================
把 deploy/ 下的 run.py 全流程包装成一个可执行程序。

与源码运行的区别：
  - 程序所在目录 = exe 所在目录（不是临时解包目录）
  - 数据文件与 exe 同目录
  - 不依赖目标机安装 Python

用法：
    直接双击 exe，或在命令行执行
        营销库迁移核对工具.exe           全流程
        营销库迁移核对工具.exe --check   只做环境自检
"""
import os
import sys

# ---- 关键：冻结后 sys._MEIPASS 是解包临时目录，不能用来找数据 ----
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    if os.path.basename(APP_DIR) == "deploy":
        APP_DIR = os.path.dirname(APP_DIR)

# 脚本自身所在目录（打包后即 exe 目录）
sys.path.insert(0, APP_DIR)

# 打包后 deploy/ 内的模块被收进 exe，需要从解包目录导入
if getattr(sys, "frozen", False):
    sys.path.insert(0, getattr(sys, "_MEIPASS", APP_DIR))


def main():
    import bootstrap  # noqa: F401  编码与 sys.path 隔离
    import run

    # 让 run.py 认为自己也住在 APP_DIR
    run.HERE = APP_DIR
    run.ROOT = APP_DIR

    argv = [sys.argv[0]] + sys.argv[1:]
    sys.argv = argv
    return run.main()


if __name__ == "__main__":
    try:
        rc = main()
    except SystemExit:
        raise
    except Exception:
        import traceback
        traceback.print_exc()
        rc = 1
    if getattr(sys, "frozen", False):
        try:
            input("\n按回车键退出 . . .")
        except Exception:
            pass
    sys.exit(rc if isinstance(rc, int) else 0)
