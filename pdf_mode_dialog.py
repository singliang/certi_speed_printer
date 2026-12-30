# -*- coding: utf-8 -*-
"""导出 PDF 前的「合并 / 每位学生一个」选择框。"""

import tkinter as tk
from tkinter import ttk

import pdf_export

_HINTS = {
    pdf_export.MODE_MERGE: "所有奖状按名单顺序排进同一个 PDF，一页一位；\n"
                            "适合整批打印、交档或发到群里。",
    pdf_export.MODE_SPLIT: "每位学生单独存一个 PDF，文件名形如「奖状-001-张三.pdf」；\n"
                           "适合逐个发给家长，或只打印个别人的。\n"
                           "下一处会让你选一个文件夹把所有文件放进去。",
}


class PdfModeDialog(tk.Toplevel):
    """模态对话框；确定后 self.result = "merge" / "split"，取消为 None。"""

    def __init__(self, master, current=pdf_export.MODE_MERGE, count=0):
        super().__init__(master)
        self.title("导出 PDF")
        self.resizable(False, False)
        self.result = None
        self.mode_var = tk.StringVar(value=pdf_export.normalize_mode(current))

        body = ttk.Frame(self, padding=16)
        body.pack(fill=tk.BOTH, expand=True)

        title = "本次共 %d 位学生，PDF 想怎么存？" % count if count else "PDF 想怎么存？"
        ttk.Label(body, text=title, font=("Microsoft YaHei UI", 10, "bold")).pack(
            anchor="w", pady=(0, 10))

        for mode in pdf_export.MODES:
            row = ttk.Frame(body)
            row.pack(anchor="w", fill=tk.X, pady=(0, 2))
            ttk.Radiobutton(row, text=pdf_export.MODE_LABELS[mode], value=mode,
                            variable=self.mode_var,
                            command=self._refresh_hint).pack(anchor="w")
            ttk.Label(row, text=_HINTS[mode], foreground="#777777",
                      justify=tk.LEFT).pack(anchor="w", padx=(22, 0), pady=(0, 8))

        self.hint_var = tk.StringVar()
        ttk.Label(body, textvariable=self.hint_var, foreground="#555555",
                  wraplength=420, justify=tk.LEFT).pack(anchor="w", pady=(2, 0))

        bar = ttk.Frame(body)
        bar.pack(anchor="e", pady=(14, 0))
        ttk.Button(bar, text="取消", width=9, command=self._cancel).pack(side=tk.RIGHT)
        ttk.Button(bar, text="继续", width=9,
                   command=self._ok).pack(side=tk.RIGHT, padx=(0, 6))

        self._refresh_hint()
        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self._cancel())
        self.transient(master)
        self.update_idletasks()
        self._center_on(master)
        self.grab_set()

    def _refresh_hint(self):
        mode = pdf_export.normalize_mode(self.mode_var.get())
        if mode == pdf_export.MODE_SPLIT:
            self.hint_var.set("选完方式后会让你选目标位置：合并模式选一个 .pdf 文件名，"
                              "拆分模式选一个文件夹。")
        else:
            self.hint_var.set("选完方式后会让你选保存位置与文件名。")

    def _center_on(self, master):
        try:
            x = master.winfo_rootx() + (master.winfo_width() - self.winfo_width()) // 2
            y = master.winfo_rooty() + (master.winfo_height() - self.winfo_height()) // 3
            self.geometry("+%d+%d" % (max(0, x), max(0, y)))
        except Exception:
            pass

    def _ok(self):
        self.result = pdf_export.normalize_mode(self.mode_var.get())
        self.destroy()

    def _cancel(self):
        self.result = None
        self.destroy()


def ask_mode(master, current=pdf_export.MODE_MERGE, count=0):
    """弹出选择框；返回 "merge" / "split"，取消返回 None。"""
    dialog = PdfModeDialog(master, current=current, count=count)
    master.wait_window(dialog)
    return dialog.result
