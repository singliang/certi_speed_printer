# -*- coding: utf-8 -*-
"""输入注册码对话框：显示本机机器码 / 子指纹，校验后立即生效，不要求重启。

流程（与 wx-downloader 一致）：
1. 客户把「机器码 + 子指纹」那一行发给签发人（点「复制整行」，或「保存注册信息」存成 json）；
2. 签发人用 tools\\keygen.py（或算号器 GUI）按 pid=CertiSpeed 签发注册码；
3. 客户把注册码整段粘进来，点「激活」。
"""

import json
import os
import time
import tkinter as tk
from datetime import datetime
from tkinter import messagebox, ttk

import license_manager as lic
from app_version import APP_TITLE


class LicenseDialog(tk.Toplevel):
    def __init__(self, master, app):
        super().__init__(master)
        self.app = app
        self.title("输入注册码 · %s" % APP_TITLE)
        self.geometry("680x580")
        self.minsize(620, 520)
        self.transient(master)
        self.var_machine = tk.StringVar()
        self.var_parts = tk.StringVar()
        self.var_customer = tk.StringVar(value=self._saved("license_customer"))
        self.var_contact = tk.StringVar(value=self._saved("license_contact"))
        self.var_hint = tk.StringVar(
            value="注册码只对 %s、且只对本机机器码有效" % lic.PRODUCT_ID)
        self._build()
        self._load_hwid()
        try:
            self.grab_set()
        except tk.TclError:
            pass
        self.bind("<Escape>", lambda _e: self.destroy())

    # ------------------------------------------------------------ 配置存取
    def _saved(self, key):
        try:
            return self.app.cfg.get("license", key, "") or ""
        except Exception:
            return ""

    def _remember(self, key, value):
        try:
            self.app.cfg.set("license", key, value, save=True)
        except Exception:
            pass

    # ------------------------------------------------------------ 界面
    def _build(self):
        pad = {"padx": 10, "pady": 6}

        frm1 = ttk.LabelFrame(self, text="① 本机机器码（发给签发人）")
        frm1.pack(fill="x", **pad)
        frm1.columnconfigure(1, weight=1)
        ttk.Label(frm1, text="机器码").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm1, textvariable=self.var_machine, state="readonly").grid(
            row=0, column=1, sticky="ew", pady=6)
        ttk.Button(frm1, text="复制", width=8,
                   command=lambda: self._copy(self.var_machine.get())).grid(row=0, column=2, padx=4)
        ttk.Button(frm1, text="重新采集", width=10,
                   command=lambda: self._load_hwid(force=True)).grid(row=0, column=3, padx=(0, 6))
        ttk.Label(frm1, text="子指纹").grid(row=1, column=0, sticky="w", padx=6, pady=(0, 6))
        ttk.Entry(frm1, textvariable=self.var_parts, state="readonly").grid(
            row=1, column=1, sticky="ew", pady=(0, 6))
        ttk.Button(frm1, text="复制整行", width=10,
                   command=self._copy_bundle).grid(row=1, column=2, padx=4, pady=(0, 6))
        ttk.Label(frm1, text="签发时把这一整行给签发人（机器码 + 子指纹）",
                  foreground="#777").grid(row=2, column=0, columnspan=4, sticky="w",
                                          padx=6, pady=(0, 6))

        frm2 = ttk.LabelFrame(self, text="② 客户信息（保存注册信息前必填）")
        frm2.pack(fill="x", **pad)
        frm2.columnconfigure(1, weight=1)
        ttk.Label(frm2, text="客户名称").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        self.ent_customer = ttk.Entry(frm2, textvariable=self.var_customer)
        self.ent_customer.grid(row=0, column=1, sticky="ew", pady=6, padx=(0, 6))
        ttk.Label(frm2, text="联系方式").grid(row=1, column=0, sticky="w", padx=6, pady=(0, 6))
        self.ent_contact = ttk.Entry(frm2, textvariable=self.var_contact)
        self.ent_contact.grid(row=1, column=1, sticky="ew", pady=(0, 6), padx=(0, 6))
        ttk.Label(frm2, text="微信 / QQ / 手机，方便签发人对号；两项都要填才能保存注册信息",
                  foreground="#777").grid(row=2, column=0, columnspan=2, sticky="w",
                                          padx=6, pady=(0, 6))

        frm3 = ttk.LabelFrame(self, text="③ 注册码（整段粘贴）")
        frm3.pack(fill="both", expand=True, **pad)
        self.text_lic = tk.Text(frm3, height=6, wrap="char", font=("Consolas", 9))
        self.text_lic.pack(fill="both", expand=True, padx=8, pady=6)

        frm4 = ttk.Frame(self)
        frm4.pack(fill="x", **pad)
        self.label_msg = tk.Label(frm4, textvariable=self.var_hint, anchor="w", justify="left",
                                  fg="#555", wraplength=640)
        self.label_msg.pack(fill="x")

        btns = ttk.Frame(self)
        btns.pack(fill="x", **pad)
        ttk.Button(btns, text="保存注册信息", width=14,
                   command=self._save_request).pack(side="left")
        ttk.Button(btns, text="激活", width=12, command=self._activate).pack(side="right")
        ttk.Button(btns, text="取消", width=10, command=self.destroy).pack(side="right", padx=(0, 8))

    # ------------------------------------------------------------ 数据
    def _load_hwid(self, force=False):
        if force:
            hwid = lic.hwid_info(force=True)
            self.app.hwid = hwid
            self.app.lic_status = lic.license_status()
            self.app._refresh_license_ui()
        hwid = getattr(self.app, "hwid", None) or lic.hwid_info()
        self.var_machine.set(lic.group_hwid(hwid.get("hwid", ""))
                             if hwid.get("hwid") else "（采集失败，请点重新采集）")
        self.var_parts.set(",".join(hwid.get("parts") or []))

    def _bundle(self):
        hwid = getattr(self.app, "hwid", None) or {}
        code = lic.group_hwid(hwid.get("hwid", ""))
        parts = ",".join(hwid.get("parts") or [])
        return ("%s|%s" % (code, parts)) if code else ""

    def _copy_bundle(self):
        self._copy(self._bundle())

    def _copy(self, text):
        if not text:
            self._set_msg("没有可复制的内容", "#8a1f1f")
            return
        try:
            self.clipboard_clear()
            self.clipboard_append(text)
        except tk.TclError:
            self._set_msg("复制失败，请手动选中复制", "#8a1f1f")
            return
        self._set_msg("已复制到剪贴板", "#146c2e")

    def _set_msg(self, text, color="#555"):
        self.var_hint.set(text)
        self.label_msg.configure(fg=color)

    def _save_request(self):
        """把机器码等信息存成一个 json，客户直接发给签发人，省得手抄出错。"""
        hwid = getattr(self.app, "hwid", None) or {}
        code = lic.group_hwid(hwid.get("hwid", ""))
        if not code:
            self._set_msg("还没采集到机器码，请先点「重新采集」", "#8a1f1f")
            return
        customer = self.var_customer.get().strip()
        contact = self.var_contact.get().strip()
        missing = []
        if not customer:
            missing.append("客户名称")
        if not contact:
            missing.append("联系方式")
        if missing:
            self._set_msg("请先填写" + "和".join(missing) + "，再保存注册信息", "#8a1f1f")
            messagebox.showwarning(
                "请补全客户信息",
                "保存注册信息前请先填写：\n\n" + "\n".join("· " + m for m in missing)
                + "\n\n客户名称与联系方式是签发留档的依据，签发人需要据此对账。",
                parent=self)
            (self.ent_customer if not customer else self.ent_contact).focus_set()
            return
        parts = list(hwid.get("parts") or [])
        payload = {
            "type": "certispeed_license_request",
            "schema": 1,
            "product_id": lic.PRODUCT_ID,
            "product_name": lic.PRODUCT_NAME,
            "customer": customer,
            "contact": contact,
            "hwid": code,
            "hwid_parts": parts,
            "hwid_parts_line": ",".join(parts),
            "app_version": _app_version(),
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        target = lic.request_file_path(code)
        try:
            with open(target, "w", encoding="utf-8") as fp:
                json.dump(payload, fp, ensure_ascii=False, indent=2)
        except OSError as exc:
            self._set_msg("保存失败：%s" % exc, "#8a1f1f")
            return
        self._remember("license_customer", customer)
        self._remember("license_contact", contact)
        self._set_msg("已保存：%s（文件已覆盖更新，直接发给签发人即可）" % target,
                      "#146c2e")

    # ------------------------------------------------------------ 激活
    def _activate(self):
        text = self.text_lic.get("1.0", "end").strip()
        ok, msg = self.app.apply_license(text)
        if not ok:
            self._set_msg(msg, "#8a1f1f")
            return
        status = self.app.lic_status or {}
        if status.get("state") == "licensed":
            if status.get("permanent"):
                tail = "永久授权"
            else:
                tail = "到期 " + datetime.fromtimestamp(
                    int(status["end_at"])).strftime("%Y-%m-%d")
        else:      # 理论上不会发生：保存后复核不通过
            tail = "已保存，但状态复核未通过，请重开软件"
        self._set_msg("%s（%s）" % (msg, tail), "#146c2e")
        messagebox.showinfo("激活成功",
                            "%s\n%s\n\n导出 DOCX / PDF、打印与预览已恢复，无需重启。"
                            % (msg, tail), parent=self)
        self.destroy()


def _app_version():
    try:
        from app_version import APP_VERSION
        return APP_VERSION
    except Exception:
        return ""
