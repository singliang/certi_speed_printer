# -*- coding: utf-8 -*-
"""关于窗口：产品介绍、三步用法、注册价格、本机授权、联系方式。

版式与同系列工具（wx-downloader GUI）的「关于」保持一致：
浅蓝抬头 + 四个分组框 + 底部说明，联系方式每行都带「复制」按钮。
"""

import tkinter as tk
from tkinter import ttk

import license_manager

CONTACT_QQ = "87807564"
CONTACT_WECHAT = "shuiyueju8"
CONTACT_EMAIL = "singliang@163.com"

ABOUT_FEATURES = [
    ("批量", "一次导入 Excel 名单，按名单顺序一页一份，几百张也一次出齐"),
    ("模板", "Word 模板随你改，{{姓名}} 等占位符自动填，字体字号沿用模板"),
    ("映射", "右侧映射表一列一个占位符：绿色同名、红色不一致，右键可改对应哪一列"),
    ("背景与印章", "背景目录里的图点选即用；印章可在预览里拖动定位，默认 4cm"),
    ("出件", "导出 DOCX 不依赖 WPS；PDF 可合并成一个或每位学生一个；打印可选打印机与份数"),
    ("预览", "先出整批预览再打印，可缩放翻页核对；参数没变的再次打开秒开"),
    ("授权", "试用 10 天；注册码与本机机器码绑定，换机需重新签发"),
]

ABOUT_STEPS = [
    "① 点左栏「导入 Excel 名单」，选择名单文件（首次会定位到 EXE 所在目录）",
    "② 确认顶部模板、方向、背景与印章；不确定就先点「预览效果」核对版式",
    "③ 点「导出 DOCX」「导出 PDF」或「打印」；文件落在默认导出位置",
]

# 每年按 365 天计；「永久」按 100 年签发
ABOUT_PRICES = (
    ("1 年", "30 元"),
    ("2 年", "50 元"),
    ("3 年", "60 元"),
    ("永久", "100 元"),
)

ABOUT_FOOTNOTE = (
    "本工具用于学校、培训机构与个人制作证书、奖状、荣誉证书等文书；"
    "请在授权范围内使用，不要用于伪造、冒用他人名义的证明文件。"
)


class AboutDialog(tk.Toplevel):
    """关于 / 介绍 / 价格 / 本机授权 / 联系方式。"""

    def __init__(self, master, app):
        super().__init__(master)
        self.app = app
        self.title("关于 · 证书/奖状速打")
        self.geometry("700x830")
        self.minsize(660, 600)
        self.transient(master)
        self.var_tip = tk.StringVar(value="")
        self._build()
        try:
            self.grab_set()
        except tk.TclError:
            pass
        self.bind("<Escape>", lambda _e: self.destroy())
        try:
            self.focus_set()
        except tk.TclError:
            pass

    # ------------------------------------------------------------ 构建
    def _build(self):
        from app_version import APP_TITLE, APP_VERSION

        pad = {"padx": 12, "pady": 5}
        bg = "#eef3fb"

        # 内容较长，外面套一层可滚动区域，小屏也不会被切掉
        outer = tk.Frame(self)
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, borderwidth=0, highlightthickness=0)
        bar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        body = tk.Frame(canvas)
        body.bind("<Configure>",
                  lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        window_id = canvas.create_window((0, 0), window=body, anchor="nw")
        canvas.bind("<Configure>",
                    lambda e: canvas.itemconfigure(window_id, width=e.width))
        canvas.configure(yscrollcommand=bar.set)
        canvas.pack(side="left", fill="both", expand=True)
        bar.pack(side="right", fill="y")
        self.canvas = canvas
        canvas.bind("<MouseWheel>", self._on_wheel)
        body.bind("<MouseWheel>", self._on_wheel)

        head = tk.Frame(body, bg=bg)
        head.pack(fill="x")
        tk.Label(head, text=APP_TITLE, bg=bg, fg="#12365e",
                 font=("Microsoft YaHei UI", 16, "bold"), anchor="w").pack(
            fill="x", padx=12, pady=(12, 2))
        tk.Label(head, text="%s · Excel 名单 + Word 模板批量出 16K 奖状 · %s"
                           % (APP_VERSION, license_manager.PRODUCT_ID),
                 bg=bg, fg="#44607f", anchor="w").pack(fill="x", padx=12, pady=(0, 12))

        # 功能与边界
        feat_box = ttk.LabelFrame(body, text="功能与边界")
        feat_box.pack(fill="x", **pad)
        feat = tk.Text(feat_box, height=len(ABOUT_FEATURES), wrap="word",
                       relief="flat", font=("Microsoft YaHei UI", 9))
        feat.pack(fill="x", padx=8, pady=6)
        for name, desc in ABOUT_FEATURES:
            feat.insert("end", "· %s：%s\n" % (name, desc))
        feat.configure(state="disabled")

        # 三步用法
        step_box = ttk.LabelFrame(body, text="三步用法")
        step_box.pack(fill="x", **pad)
        steps = tk.Text(step_box, height=len(ABOUT_STEPS), wrap="word",
                        relief="flat", font=("Microsoft YaHei UI", 9))
        steps.pack(fill="x", padx=8, pady=6)
        steps.insert("end", "\n".join(ABOUT_STEPS))
        steps.configure(state="disabled")

        # 注册价格
        price_box = ttk.LabelFrame(body, text="注册价格")
        price_box.pack(fill="x", **pad)
        price_row = ttk.Frame(price_box)
        price_row.pack(fill="x", padx=8, pady=(6, 2))
        for col, (term, amount) in enumerate(ABOUT_PRICES):
            cell = ttk.Frame(price_row)
            cell.grid(row=0, column=col, sticky="w", padx=(0, 26))
            ttk.Label(cell, text=term, foreground="#44607f").pack(anchor="w")
            ttk.Label(cell, text=amount, foreground="#12365e",
                      font=("Microsoft YaHei UI", 13, "bold")).pack(anchor="w")
        ttk.Label(
            price_box,
            text="注册码与本机机器码绑定，换机需重新签发；付款与开票请联系下方任意渠道。",
            foreground="#777",
        ).pack(anchor="w", padx=8, pady=(0, 6))

        # 本机授权（原来主界面的「机器码」按钮挪到这里）
        lic_box = ttk.LabelFrame(body, text="本机授权")
        lic_box.pack(fill="x", **pad)
        lic_box.columnconfigure(1, weight=1)
        ttk.Label(lic_box, text="状态").grid(row=0, column=0, sticky="w",
                                                padx=(8, 6), pady=3)
        self.var_state = tk.StringVar(value=self._status_text())
        state_label = ttk.Label(lic_box, textvariable=self.var_state,
                                foreground=self._status_color())
        state_label.grid(row=0, column=1, columnspan=2, sticky="w", pady=3)
        ttk.Label(lic_box, text="机器码").grid(row=1, column=0, sticky="w",
                                              padx=(8, 6), pady=3)
        self.var_hwid = tk.StringVar(value=self._hwid_text())
        entry = ttk.Entry(lic_box, textvariable=self.var_hwid, state="readonly")
        entry.grid(row=1, column=1, sticky="ew", pady=3)
        ttk.Button(lic_box, text="复制", width=8,
                   command=lambda: self._copy(self.var_hwid.get())).grid(
            row=1, column=2, padx=(6, 8), pady=3)
        ttk.Label(lic_box, text="换机 / 重装系统后机器码会变，需按新机器码重新签发注册码。",
                  foreground="#777").grid(row=2, column=0, columnspan=3, sticky="w",
                                          padx=8, pady=(0, 6))

        # 联系方式
        contact = ttk.LabelFrame(body, text="联系方式（点右侧「复制」）")
        contact.pack(fill="x", **pad)
        contact.columnconfigure(1, weight=1)
        for row, (label, value) in enumerate(
            (("QQ", CONTACT_QQ), ("微信", CONTACT_WECHAT), ("邮箱", CONTACT_EMAIL))
        ):
            ttk.Label(contact, text=label).grid(row=row, column=0, sticky="w",
                                                padx=(8, 6), pady=3)
            item = ttk.Entry(contact, state="normal")
            item.insert(0, value)
            item.configure(state="readonly")
            item.grid(row=row, column=1, sticky="ew", pady=3)
            ttk.Button(contact, text="复制", width=8,
                       command=lambda v=value: self._copy(v)).grid(
                row=row, column=2, padx=(6, 8), pady=3)
        ttk.Label(contact, text="反馈问题时请附上窗口底部状态栏的提示，以及 %TEMP%\\cert_app.log 的最后几行",
                  foreground="#777").grid(row=3, column=0, columnspan=3, sticky="w",
                                          padx=8, pady=(0, 6))

        tk.Label(body, text=ABOUT_FOOTNOTE, anchor="w", justify="left", fg="#777",
                 wraplength=640).pack(fill="x", padx=14, pady=(2, 6))

        self.notebook_bottom = body         # 供 _reload 用
        self.var_state_label = state_label

        bottom = ttk.Frame(self)
        bottom.pack(fill="x", padx=12, pady=(2, 8))
        tk.Label(bottom, textvariable=self.var_tip, anchor="w", fg="#2e7d32").pack(side="left")
        ttk.Button(bottom, text="关闭", width=10, command=self.destroy).pack(side="right")
        ttk.Button(bottom, text="复制全部联系方式", width=18,
                   command=self._copy_all).pack(side="right", padx=(0, 8))

    # ------------------------------------------------------------ 数据
    def _status_text(self):
        app = self.app
        try:
            text = license_manager.license_headline(app.lic_status)[0]
        except Exception:
            return "（读取中…）"
        return text

    def _status_color(self):
        try:
            state = (self.app.lic_status or {}).get("state")
        except Exception:
            state = ""
        return {"licensed": "#2e7d32", "trial": "#1b5e9b"}.get(state, "#b25000")

    def _hwid_text(self):
        hwid = (getattr(self.app, "hwid", None) or {}).get("hwid", "")
        return license_manager.group_hwid(hwid) if hwid else "（正在采集…）"

    def refresh(self):
        """授权状态变化后（激活成功、重新采集）由主界面回调。"""
        try:
            self.var_state.set(self._status_text())
            self.var_hwid.set(self._hwid_text())
            self.var_state_label.configure(foreground=self._status_color())
        except tk.TclError:
            pass

    # ------------------------------------------------------------ 交互
    def _copy(self, text):
        try:
            self.clipboard_clear()
            self.clipboard_append(text)
        except tk.TclError:
            return
        self.var_tip.set("已复制：%s" % text)

    def _copy_all(self):
        self._copy("QQ：%s  微信：%s  邮箱：%s"
                   % (CONTACT_QQ, CONTACT_WECHAT, CONTACT_EMAIL))

    def _on_wheel(self, event):
        delta = 0
        if getattr(event, "num", None) == 4:
            delta = -1
        elif getattr(event, "num", None) == 5:
            delta = 1
        elif getattr(event, "delta", 0):
            delta = -1 if event.delta > 0 else 1
        if not delta:
            return
        try:
            self.canvas.yview_scroll(delta * 2, "units")
        except tk.TclError:
            pass
