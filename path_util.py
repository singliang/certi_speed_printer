# -*- coding: utf-8 -*-
"""路径与文件工具：EXE 目录定位、资源读取、可写性检查。

关键约定（见提示词第 3 节）：
- EXE 目录一律用 sys.executable 推导，禁止 os.getcwd()（快捷方式启动时是 System32）
- 打包后的资源一律走 resource_path()（--onefile 下 __file__ 指向 _MEIPASS）
"""

import os
import sys
import tempfile

APP_NAME = "奖状套打"
APP_NAME_EN = "CertificatePrinter"


def get_app_dir() -> str:
    """返回程序所在目录（打包后为 EXE 目录）。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_config_dir() -> str:
    return os.path.join(get_app_dir(), "config")


def get_config_path() -> str:
    return os.path.join(get_config_dir(), "config.ini")


def resource_path(rel: str) -> str:
    """读取随包资源（--onefile 下位于 _MEIPASS）。"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


def get_user_template_dir() -> str:
    """模板目录：程序目录下的 templates（与 EXE 同处，便于整体拷贝/备份）。"""
    return os.path.join(get_app_dir(), "templates")


def get_legacy_template_dir() -> str:
    """旧版模板目录（%APPDATA%/奖状套打/templates），仅用于迁移与只读兜底。"""
    appdata = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(appdata, APP_NAME, "templates")


def get_log_path() -> str:
    return os.path.join(tempfile.gettempdir(), "cert_app.log")


SAMPLE_XLSX_NAME = "示例名单.xlsx"


def sample_list_candidates():
    """「加载示例」要找的示例名单，按优先级返回候选路径。

    先看程序目录（便于用户替换成自己的名单），再退回打包进 EXE 的资源，
    这样只拷贝 EXE、身边没有 示例\\ 目录也能加载示例。
    """
    app_dir = get_app_dir()
    return [
        os.path.join(app_dir, "示例", SAMPLE_XLSX_NAME),
        os.path.join(app_dir, SAMPLE_XLSX_NAME),
        resource_path(os.path.join("示例", SAMPLE_XLSX_NAME)),
    ]


def find_sample_list():
    """返回第一个真实存在的示例名单路径；都没有则返回首个候选（用于提示）。"""
    candidates = sample_list_candidates()
    for path in candidates:
        if os.path.isfile(path):
            return path
    return candidates[0]


def get_temp_dir() -> str:
    d = os.path.join(tempfile.gettempdir(), "cert_app_tmp")
    ensure_dir(d)
    return d


def ensure_dir(path: str) -> bool:
    try:
        if path and not os.path.isdir(path):
            os.makedirs(path, exist_ok=True)
        return os.path.isdir(path)
    except Exception:
        return False


def is_dir_writable(path: str) -> bool:
    """通过实际写临时文件判断目录是否可写。"""
    if not path or not os.path.isdir(path):
        return False
    probe = os.path.join(path, ".~write_test_%d.tmp" % os.getpid())
    try:
        with open(probe, "wb") as f:
            f.write(b"0")
        os.remove(probe)
        return True
    except Exception:
        try:
            if os.path.exists(probe):
                os.remove(probe)
        except Exception:
            pass
        return False


def is_file_writable(path: str) -> bool:
    """目标文件是否可写：不存在时看父目录，存在时尝试追加打开。"""
    if not path:
        return False
    parent = os.path.dirname(os.path.abspath(path)) or "."
    if not os.path.isdir(parent):
        return ensure_dir(parent) and is_dir_writable(parent)
    if not os.path.exists(path):
        return is_dir_writable(parent)
    try:
        with open(path, "ab"):
            pass
        return True
    except Exception:
        return False


def unique_path(path: str) -> str:
    """若文件已存在，追加 _1/_2... 避免覆盖。"""
    if not os.path.exists(path):
        return path
    stem, ext = os.path.splitext(path)
    i = 1
    while os.path.exists("%s_%d%s" % (stem, i, ext)):
        i += 1
    return "%s_%d%s" % (stem, i, ext)
