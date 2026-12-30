# -*- coding: utf-8 -*-
"""系统打印机枚举与端口查询。

单独一层、不依赖界面：打印对话框（printer_dialog）和 WPS 打印（wps_engine）都用它。
"""

import logging

log = logging.getLogger(__name__)


def list_printers():
    """返回 (打印机名列表, 系统默认打印机名)；枚举失败时返回 ([], "")。"""
    try:
        import win32print
    except Exception as exc:      # pywin32 没装好
        log.warning("无法导入 win32print：%s", exc)
        return [], ""

    names = []
    try:
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        for item in win32print.EnumPrinters(flags, None, 2):
            name = (item.get("pPrinterName") or "").strip()
            if name and name not in names:
                names.append(name)
    except Exception as exc:
        log.warning("枚举打印机失败：%s", exc)

    try:
        default = (win32print.GetDefaultPrinter() or "").strip()
    except Exception:
        default = ""
    return names, default


def printer_port(name):
    """打印机端口名（给「名称 on 端口」的 ActivePrinter 写法用），查不到返回空串。"""
    try:
        import win32print
        handle = win32print.OpenPrinter(name)
        try:
            info = win32print.GetPrinter(handle, 2)
        finally:
            win32print.ClosePrinter(handle)
        return (info.get("pPortName") or "").strip()
    except Exception as exc:
        log.info("查打印机端口失败（%s）：%s", name, exc)
        return ""
