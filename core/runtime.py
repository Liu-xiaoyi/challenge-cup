# -*- coding: utf-8 -*-
"""运行路径解析：区分「只读资源目录」和「可写数据目录」。

源码运行时两者都是项目根目录；PyInstaller 打包后：
- RES_DIR 指向 exe 临时解包目录，里面有 index.html 和编译后的模块；
- APP_DIR 指向 exe 所在目录，用来放词表、日志、输出等用户数据。
"""
import os
import sys
import tempfile

FROZEN = getattr(sys, "frozen", False)


def _source_root():
    # core/runtime.py -> core -> 项目根
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _resource_dir():
    if FROZEN:
        return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
    return _source_root()


def _writable_app_dir():
    if FROZEN:
        candidate = os.path.dirname(os.path.abspath(sys.executable))
    else:
        candidate = _source_root()

    try:
        os.makedirs(candidate, exist_ok=True)
        probe = os.path.join(candidate, ".write_probe")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
        return candidate
    except Exception:
        base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
        fallback = os.path.join(base, "挑战杯审核助手")
        os.makedirs(fallback, exist_ok=True)
        return fallback


RES_DIR = _resource_dir()
APP_DIR = _writable_app_dir()

VERSION = "1.0.0"
APP_NAME = "挑战杯材料审核助手"
