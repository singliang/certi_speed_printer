# -*- coding: utf-8 -*-
"""主界面：模板选择/上传/扫描、Excel 导入、导出 DOCX、导出 PDF、打印、数据表与状态栏。

约定（见提示词第 6 节 5.7）：
- 顶部：模板下拉 + 上传 + 导出 Excel 模板 + 预览 + 方向 + 背景 + 印章
- 左侧：导入 Excel / 导出 DOCX / 导出 PDF / 打印 / 加载示例 / 清空
- 右侧：占位符映射 + 数据表格
- 底部：操作反馈 + WPS 探测结果
- WPS 不可用时仅禁用 PDF 与打印，导出 DOCX 始终可用
"""

import json
import logging
import os
import shutil
import threading
import time
import tkinter as tk
import uuid
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk

import excel_parser
import excel_template
import license_manager
import pdf_export
import pdf_mode_dialog
import printer_dialog
import template_manager
import word_generator
import wps_engine
from excel_parser import FIELD_LABELS, ParseResult
from about_dialog import AboutDialog
from license_dialog import LicenseDialog
from path_util import (find_sample_list, get_app_dir, get_temp_dir, is_file_writable,
                       resource_path)

# 背景下拉（与模板下拉同一套做法）：首项「无背景」= 本次不带，
# 其余项就是背景目录里的图片，点一下直接用；别的目录由旁边「浏览背景图」导进来
BG_NONE_LABEL = "（无背景）"

# 印章下拉：首项「无印章」= 本次不盖章，其余是印章目录里的图，别的目录「浏览印章」导入
SEAL_NONE_LABEL = "（无印章）"

# 左下角「背景预览」缩略图的画布尺寸（像素）
BG_THUMB_W, BG_THUMB_H = 132, 92

from placeholder_replacer import (MAP_COL_PREFIX, MAP_FIELD_PREFIX, MAP_FIELDS,
                                  SPECIAL_FIELDS, alias_field, mapping_target,
                                  normalize_mapping)
from preview_window import PreviewWindow
from settings_dialog import DEFAULTS, MANAGED as MANAGED_KEYS, SettingsDialog
from template_manager import ORIENTATION_LABELS

log = logging.getLogger(__name__)

NO_TEMPLATE_TEXT = "（无可用模板）"
ORIENTATION_BY_LABEL = {"横向": "landscape", "纵向": "portrait"}

# 映射表标色：同名一致=绿，不一致/没这一列=红，还没导名单=中性
MAP_OK_COLOR = "#1a7f37"
MAP_WARN_COLOR = "#c62828"
MAP_NONE_COLOR = "#555555"
# 映射表细网格线（1px 浅灰）
MAP_GRID_COLOR = "#d9d9d9"


def _norm_name(text):
    """比对表头/占位符名用：去空白、标点，转小写。"""
    return "".join(ch for ch in str(text or "").strip().lower()
                   if ch.isalnum()).replace("　", "")


class CertificateApp:
    def __init__(self, root, config):
        self.root = root
        self.cfg = config
        self.template_path = None
        self.templates = []
        self.placeholders = []
        self.mapping = {}
        self.map_cells = {}           # 占位符 → (占位符行标签, 名单字段行标签)
        self.excel_headers = []       # 当前导入表格的表头（映射选项就是这些列名）
        self.parse_result = None
        self.field_map = {}
        self.wps_status = None
        self.background_image = None
        self.no_background = True
        self.seal_image = None
        self.no_seal = True
        self._preview_win = None
        # 授权：先用一个「试用中」占位，机器码采集要 1~2 秒，放后台算完再刷新
        self.hwid = {}
        self.lic_status = {"state": "trial", "remaining_secs": license_manager.TRIAL_SECONDS}
        self._license_after = []
        self._lic_ready = None          # 后台线程只写这里，主线程轮询取
        self._lic_dialog = None
        self._about_win = None

        self._build_menu()
        self._build_ui()
        self._load_state()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._probe_wps_async()
        self._load_license_async()

    # ------------------------------------------------------------ 菜单与配置
    def _build_menu(self):
        menubar = tk.Menu(self.root)
        cfg_menu = tk.Menu(menubar, tearoff=0)
        cfg_menu.add_command(label="默认参数设置…", accelerator="Ctrl+,",
                             command=self.open_settings)
        cfg_menu.add_separator()
        cfg_menu.add_command(label="输入注册码…", command=self.open_license_dialog)
        cfg_menu.add_command(label="本机机器码…", command=self._license_refresh_clicked)
        cfg_menu.add_separator()
        cfg_menu.add_command(label="打开配置文件", command=self._open_config_file)
        cfg_menu.add_separator()
        cfg_menu.add_command(label="恢复默认配置…", command=self._reset_config)
        cfg_menu.add_separator()
        cfg_menu.add_command(label="退出", command=self._on_close)
        menubar.add_cascade(label="配置", menu=cfg_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="使用流程", command=self._show_workflow)
        help_menu.add_command(label="关于", command=self._about)
        menubar.add_cascade(label="帮助", menu=help_menu)

        self.root.config(menu=menubar)
        self.root.bind("<Control-comma>", lambda _e: self.open_settings())

    def open_settings(self):
        """打开「默认参数设置」窗口，保存后就地刷新界面。"""
        dialog = SettingsDialog(self.root, self.cfg)
        self.root.wait_window(dialog)
        if dialog.result:
            self._apply_config(dialog.result)

    def _apply_config(self, values):
        """把刚保存的默认参数立刻套到界面上（模板、方向、背景、窗口尺寸）。"""
        self.refresh_templates()
        self.refresh_backgrounds()
        self.refresh_seals()

        if ("wps", "exe_path") in values or ("wps", "enabled") in values:
            wps_engine.reset_cache()      # 换了 wps.exe 或启停引擎，需要重新探测
            self._probe_wps_async()

        orientation = values.get(("page", "orientation"))
        if orientation:
            label = ORIENTATION_LABELS.get(orientation, "横向")
            if self.orient_var.get() != label:
                self.orient_var.set(label)
                self._on_orientation_selected()
            else:
                self._auto_pick_bundled_template(orientation)
                self.scan_current_template()

        width = values.get(("ui", "window_width"))
        height = values.get(("ui", "window_height"))
        if width and height:
            try:
                self.root.geometry("%dx%d" % (int(width), int(height)))
            except Exception:
                pass

        self.status_var.set("配置已保存并生效：%s" % self.cfg.path)
        log.info("配置已更新：%d 项 → %s", len(values), self.cfg.path)
        if self.cfg.readonly:
            messagebox.showwarning(
                "配置未落盘",
                "%s，修改只在本次运行生效。\n可把程序换到可写目录，或用管理员权限运行。"
                % (self.cfg.readonly_reason or "配置目录不可写"), parent=self.root)

    def _open_config_file(self):
        path = self.cfg.path
        if not os.path.isfile(path):
            messagebox.showinfo("配置文件", "配置文件尚未生成：\n%s" % path,
                                parent=self.root)
            return
        try:
            os.startfile(path)     # noqa: 用系统默认编辑器打开
        except Exception as exc:
            messagebox.showwarning("打不开配置文件",
                                   "%s\n可手工打开：%s" % (exc, path), parent=self.root)

    def _reset_config(self):
        if not messagebox.askyesno(
                "恢复默认配置",
                "把所有默认参数恢复为出厂值？\n（占位符映射与你导入的数据不受影响）",
                parent=self.root):
            return
        values = {key: DEFAULTS[key] for key in MANAGED_KEYS if key in DEFAULTS}
        self.cfg.update(values)
        self._apply_config(values)
        self.status_var.set("默认参数已恢复出厂值")

    def _load_icon(self, rel):
        """加载随包小图标（PNG）；缺文件或格式不对就返回 None，按钮退化成纯文字。"""
        try:
            path = resource_path(rel)
            if not os.path.isfile(path):
                return None
            return tk.PhotoImage(file=path)
        except Exception:      # noqa: BLE001 图标只是装饰，不应影响启动
            return None

    def _show_workflow(self):
        messagebox.showinfo(
            "使用流程",
            "1. 导入名单：左侧「导入 Excel 名单」，表头为 姓名、班级、奖项、颁发单位、日期。\n"
            "2. 选模板：顶部下拉选；新模板点「上传 Word 模板」，里面用 {{姓名}} 这类占位符。\n"
            "3. 选完模板自动扫占位符，右侧对照表标红标绿、右键可改绑（模板改过按 F5 重扫）。\n"
            "4. 方向、背景、印章一般不用改（默认横向、无背景、无印章）。\n"
            "5. 点「预览效果」看一眼排版；印章在预览图上拖到合适位置，松手即保存。\n"
            "6. 导出 DOCX / 导出 PDF / 打印（PDF 和打印要装 WPS）。导出 PDF 时会问你要\n"
            "   「合并成一个 PDF」还是「每位学生一个 PDF」，选一次下次就记住了。\n"
            "7. 点左栏「打开导出目录」取文件。\n\n"
            "默认值（模板、纸张、方向、颁奖单位、背景、印章、导出位置）在「配置 → 默认参数设置…」改。",
            parent=self.root)

    def _about(self):
        """打开「关于」窗口（版式与同系列工具一致：功能、用法、价格、授权、联系方式）。"""
        win = getattr(self, "_about_win", None)
        if win is not None and getattr(win, "winfo_exists", None) and win.winfo_exists():
            try:
                win.refresh()
                win.lift()
                win.focus_set()
            except tk.TclError:
                self._about_win = None
            else:
                return
        try:
            self._about_win = AboutDialog(self.root, self)
        except Exception as exc:      # noqa: BLE001 极端情况下退化成一条提示
            log.exception("关于窗口打开失败：%s", exc)
            self._about_win = None
            messagebox.showerror("关于", "关于窗口打开失败：%s" % exc, parent=self.root)

    def _refresh_about(self):
        win = getattr(self, "_about_win", None)
        try:
            if win is not None and win.winfo_exists():
                win.refresh()
        except tk.TclError:
            self._about_win = None

    # ------------------------------------------------------------ 界面
    def _build_ui(self):
        from app_version import APP_TITLE
        self.root.title(APP_TITLE)
        width = self.cfg.get_int("ui", "window_width", 1200)
        height = self.cfg.get_int("ui", "window_height", 800)
        # 小屏（如 1024×768）下按屏幕可用尺寸收敛，避免状态栏被切掉
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        width = max(900, min(width, screen_w - 30))
        height = max(620, min(height, screen_h - 90))
        self.root.geometry("%dx%d" % (width, height))
        self.root.minsize(880, 600)

        style = ttk.Style()
        try:
            style.theme_use("vista")
        except Exception:
            pass
        ui_font = ("Microsoft YaHei UI", 9)
        style.configure(".", font=ui_font)
        style.configure("TButton", font=ui_font)
        style.configure("TLabel", font=ui_font)
        style.configure("TCheckbutton", font=ui_font)
        style.configure("TLabelframe.Label", font=ui_font)
        style.configure("Treeview", font=ui_font, rowheight=24)
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 9, "bold"))
        self.root.option_add("*Font", ui_font)

        # ---- 顶部
        top = ttk.Frame(self.root, padding=(10, 8, 10, 4))
        top.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(top, text="模板：").pack(side=tk.LEFT)
        self.template_var = tk.StringVar()
        self.template_cb = ttk.Combobox(top, textvariable=self.template_var,
                                        state="readonly", width=22)
        self.template_cb.pack(side=tk.LEFT, padx=(0, 6))
        self.template_cb.bind("<<ComboboxSelected>>", self._on_template_selected)

        ttk.Button(top, text="上传 Word 模板", width=13,
                   command=self.upload_template).pack(side=tk.LEFT, padx=2)
        ttk.Button(top, text="导出 Excel 模板", width=13,
                   command=self.export_excel_template).pack(side=tk.LEFT, padx=2)
        preview_btn = ttk.Button(top, text="预览效果", width=11,
                                 command=self.preview)
        self._icon_preview = self._load_icon("assets/preview.png")
        if self._icon_preview is not None:
            preview_btn.configure(image=self._icon_preview, compound="left")
        preview_btn.pack(side=tk.LEFT, padx=2)
        # 选模板/上传模板都会自动扫描占位符，不再单放「扫描占位符」按钮；
        # 模板文件在外部改过又没换模板时，按 F5 重扫一遍
        self.root.bind("<F5>", self._rescan_placeholders)

        ttk.Label(top, text="方向：").pack(side=tk.LEFT, padx=(6, 0))
        current_orientation = self.cfg.get("page", "orientation", "landscape")
        self.orient_var = tk.StringVar(
            value=ORIENTATION_LABELS.get(current_orientation, "横向"))
        self.orient_cb = ttk.Combobox(top, textvariable=self.orient_var,
                                      state="readonly", width=5,
                                      values=["横向", "纵向"])
        self.orient_cb.pack(side=tk.LEFT)
        self.orient_cb.bind("<<ComboboxSelected>>", self._on_orientation_selected)

        # ---- 页面设置行：背景 + 印章（两者都是「整份文件共用的浮层」）
        page_bar = ttk.Frame(self.root, padding=(10, 0, 10, 4))
        page_bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(page_bar, text="背景：").pack(side=tk.LEFT)
        self.bg_var = tk.StringVar()   # 空值 = 还没初始化，refresh_backgrounds 按配置补上
        self.bg_cb = ttk.Combobox(page_bar, textvariable=self.bg_var,
                                  state="readonly", width=16)
        self.bg_cb.pack(side=tk.LEFT)
        self.bg_cb.bind("<<ComboboxSelected>>", self._on_background_selected)
        ttk.Button(page_bar, text="浏览背景图", width=11,
                   command=self._browse_background).pack(side=tk.LEFT, padx=(4, 0))

        ttk.Label(page_bar, text="印章：").pack(side=tk.LEFT, padx=(16, 0))
        self.seal_var = tk.StringVar()      # 空值 = 还没初始化，refresh_seals 按配置补上
        self.seal_cb = ttk.Combobox(page_bar, textvariable=self.seal_var,
                                    state="readonly", width=16)
        self.seal_cb.pack(side=tk.LEFT)
        self.seal_cb.bind("<<ComboboxSelected>>", self._on_seal_selected)
        ttk.Button(page_bar, text="浏览印章", width=9,
                   command=self._browse_seal).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Label(page_bar,
                  text="目录里的图点选即用；别的目录点浏览导入",
                  foreground="#666666").pack(side=tk.LEFT, padx=(12, 0))

        # ---- 授权状态条：试用剩余 / 已授权 / 已到期，右侧「输入注册码」「关于」
        self.lic_bar = tk.Frame(self.root, bg="#eef3fb")
        self.lic_bar.pack(side=tk.TOP, fill=tk.X)
        self.lic_var = tk.StringVar(value="授权：正在读取…")
        self.lic_label = tk.Label(self.lic_bar, textvariable=self.lic_var, anchor="w",
                                  bg="#eef3fb", fg="#12365e",
                                  font=("Microsoft YaHei UI", 9), padx=10, pady=3)
        self.lic_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(self.lic_bar, text="关于", width=8,
                   command=self._about).pack(side=tk.RIGHT, padx=(0, 8), pady=2)
        ttk.Button(self.lic_bar, text="输入注册码", width=11,
                   command=self.open_license_dialog).pack(side=tk.RIGHT, padx=(0, 4), pady=2)

        # ---- 状态栏：先于主体 pack，否则被 expand 的主体挤出可视区域
        ttk.Separator(self.root, orient=tk.HORIZONTAL).pack(side=tk.BOTTOM, fill=tk.X)
        status_bar = ttk.Frame(self.root, padding=(10, 4, 10, 5))
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(status_bar, textvariable=self.status_var).pack(side=tk.LEFT)
        self.wps_var = tk.StringVar(value="正在检测 WPS…")
        ttk.Label(status_bar, textvariable=self.wps_var,
                  foreground="#444444").pack(side=tk.RIGHT)

        # ---- 主体
        body = ttk.Frame(self.root, padding=(10, 2, 10, 4))
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        left = ttk.Frame(body)
        left.grid(row=0, column=0, sticky="nsw", padx=(0, 10))

        self.btn_import = ttk.Button(left, text="导入 Excel 名单", width=18,
                                     command=self.import_excel)
        self.btn_docx = ttk.Button(left, text="导出 DOCX", width=18,
                                   command=self.export_docx)
        self.btn_pdf = ttk.Button(left, text="导出 PDF", width=18,
                                  command=self.export_pdf, state=tk.DISABLED)
        self.btn_print = ttk.Button(left, text="打印", width=18,
                                    command=self.print_certificates, state=tk.DISABLED)
        self.btn_sample = ttk.Button(left, text="加载示例数据", width=18,
                                     command=self.load_sample)
        self.btn_clear = ttk.Button(left, text="清空", width=18, command=self.clear_data)
        self.btn_open_export = ttk.Button(left, text="打开导出目录", width=18,
                                          command=self.open_export_dir)

        for btn in (self.btn_import, self.btn_docx, self.btn_pdf,
                    self.btn_print, self.btn_sample, self.btn_clear):
            btn.pack(side=tk.TOP, fill=tk.X, pady=3)
        ttk.Separator(left, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=6)
        self.btn_open_export.pack(side=tk.TOP, fill=tk.X, pady=3)

        ttk.Separator(left, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=8)
        self.count_var = tk.StringVar(value="数据：0 条")
        ttk.Label(left, textvariable=self.count_var).pack(anchor="w")

        # ---- 左下角：当前背景图缩略图（上面背景下拉选哪张，这里就显示哪张）
        ttk.Separator(left, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(8, 6))
        thumb_frame = ttk.LabelFrame(left, text=" 背景预览 ", padding=4)
        thumb_frame.pack(side=tk.TOP, fill=tk.X)
        self.bg_thumb = tk.Canvas(thumb_frame, width=BG_THUMB_W, height=BG_THUMB_H,
                                  background="#fbfbfb", highlightthickness=1,
                                  highlightbackground=MAP_GRID_COLOR)
        self.bg_thumb.pack()
        self._bg_thumb_photo = None

        ttk.Label(left, text="映射表右键可指定名单里的列",
                  foreground="#666666").pack(anchor="w", pady=(8, 0))
        ttk.Label(left, text="PDF/打印需本机安装 WPS",
                  foreground="#666666").pack(anchor="w")

        right = ttk.Frame(body)
        right.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(0, weight=0)
        right.rowconfigure(1, weight=1)
        right.columnconfigure(0, weight=1)

        # 占位符映射：每个占位符一列，上面一行「模板占位符」、下面一行「名单标题」
        map_frame = ttk.LabelFrame(right, text=" 名单字段 ↔ 模板占位符 ", padding=6)
        map_frame.grid(row=0, column=0, sticky="nsew", pady=(0, 6))
        map_frame.rowconfigure(0, weight=0)
        map_frame.columnconfigure(0, weight=1)

        self.map_canvas = tk.Canvas(map_frame, height=74, background="#ffffff",
                                    highlightthickness=0)
        # 用户拖出来的列宽（列号 → 像素），重画映射表时沿用
        self._map_widths = {}
        self._map_drag = None
        self.map_canvas.grid(row=0, column=0, sticky="nsew")
        map_xscroll = ttk.Scrollbar(map_frame, orient=tk.HORIZONTAL,
                                    command=self.map_canvas.xview)
        map_xscroll.grid(row=1, column=0, sticky="ew")
        self.map_canvas.configure(xscrollcommand=map_xscroll.set)
        self.map_canvas.bind("<Shift-MouseWheel>",
                             lambda e: self.map_canvas.xview_scroll(
                                 -1 if e.delta > 0 else 1, "units"))
        self.map_grid = tk.Frame(self.map_canvas, background="#ffffff")
        self._map_window = self.map_canvas.create_window(
            (0, 0), window=self.map_grid, anchor="nw")
        self.map_grid.bind(
            "<Configure>",
            lambda e: self.map_canvas.configure(
                scrollregion=self.map_canvas.bbox("all")))
        self.map_canvas.bind(
            "<Configure>",
            lambda e: self.map_canvas.itemconfigure(
                self._map_window, height=e.height,
                width=max(e.width, self.map_grid.winfo_reqwidth())))
        ttk.Label(map_frame,
                  text="绿色＝名单表头与占位符同名；红色＝不一致，右键该列可选名单里的列；"
                       "拖动格子右边缘的竖线可调列宽",
                  foreground="#666666").grid(row=2, column=0, columnspan=2,
                                             sticky="w", pady=(4, 0))

        # 数据表
        data_frame = ttk.LabelFrame(right, text=" 名单数据 ", padding=6)
        data_frame.grid(row=1, column=0, sticky="nsew")
        data_frame.rowconfigure(0, weight=1)
        data_frame.columnconfigure(0, weight=1)

        self.data_tree = ttk.Treeview(data_frame, show="headings")
        self.data_tree.grid(row=0, column=0, sticky="nsew")
        y_scroll = ttk.Scrollbar(data_frame, orient=tk.VERTICAL,
                                 command=self.data_tree.yview)
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll = ttk.Scrollbar(data_frame, orient=tk.HORIZONTAL,
                                 command=self.data_tree.xview)
        x_scroll.grid(row=1, column=0, sticky="ew")
        self.data_tree.configure(yscrollcommand=y_scroll.set,
                                 xscrollcommand=x_scroll.set)

    # ------------------------------------------------------------ 初始化
    def _load_state(self):
        self.refresh_templates()
        self.refresh_backgrounds()
        self.refresh_seals()
        if self.template_path:
            self.scan_current_template()
        self.status_var.set(self._config_status())

    def _config_status(self):
        if self.cfg.readonly:
            return self.cfg.readonly_reason or "配置无法保存，本次使用默认配置"
        return "配置文件：%s" % self.cfg.path

    def refresh_templates(self, select_path=None):
        template_dir = self.cfg.template_dir()
        template_manager.ensure_default_template(template_dir)
        self.templates = template_manager.list_templates(template_dir)
        names = [os.path.basename(p) for p in self.templates]
        self.template_cb["values"] = names if names else [NO_TEMPLATE_TEXT]

        target = select_path
        if target is None:
            # 优先恢复上次打开的模板；文件被删/改名就退回默认模板名
            template_dir = self.cfg.template_dir()
            last = (self.cfg.get("template", "last_template", "") or "").strip()
            if last and os.path.isfile(last) and os.path.normcase(
                    os.path.dirname(os.path.abspath(last))) == os.path.normcase(
                    os.path.abspath(template_dir)):
                target = last
            else:
                preferred = self.cfg.get("template", "default_template",
                                         template_manager.DEFAULT_TEMPLATE_NAME)
                for path in self.templates:
                    if os.path.basename(path) == preferred:
                        target = path
                        break
                if target is None and last:
                    log.info("上次的模板已不可用：%s，改用默认模板", last)
        if target is None and self.template_path in self.templates:
            target = self.template_path
        if target is None and self.templates:
            target = self.templates[0]

        self.template_path = target
        self.template_cb.set(os.path.basename(target) if target else NO_TEMPLATE_TEXT)
        log.info("模板列表：%d 个，当前：%s", len(self.templates), target)

    def refresh_backgrounds(self):
        """背景下拉＝背景目录里的图片（可直接点选），首项是「（无背景）」。
        配置里记着的那张如果就在列表中，就直接是选中项，不再另加「默认项」条目。"""
        images = template_manager.list_images(self.cfg.background_dir())
        saved = (self.cfg.get("template", "background_image", "") or "").strip()
        names = [BG_NONE_LABEL]
        self._bg_paths = {BG_NONE_LABEL: None}
        self._bg_default_label = None
        saved_key = (os.path.normcase(os.path.abspath(saved)) if saved else "")
        for path in images:
            label = os.path.basename(path)
            # 同名文件（不同扩展名/子目录）加序号，保证每一项都能单独选中
            if label in self._bg_paths:
                stem, ext = os.path.splitext(label)
                index = 2
                while "%s(%d)%s" % (stem, index, ext) in self._bg_paths:
                    index += 1
                label = "%s(%d)%s" % (stem, index, ext)
            if saved_key and os.path.normcase(os.path.abspath(path)) == saved_key:
                self._bg_default_label = label
            names.append(label)
            self._bg_paths[label] = path
        self.bg_cb["values"] = names
        if self.bg_var.get() not in names:
            # 未初始化（空）或原来选的那张已不在列表：配置里那张在列表里就选中它
            keep = self._bg_default_label or BG_NONE_LABEL
            self.bg_var.set(keep)
        self._sync_background_choice()

    def _sync_background_choice(self):
        """按当前下拉项确定：是否带背景 + 用哪张图；左下角缩略图跟着换。"""
        label = self.bg_var.get()
        self.no_background = (label == BG_NONE_LABEL)
        self.background_image = None if self.no_background else self._bg_paths.get(label)
        if self.background_image is None:
            self.no_background = True
        self._update_background_thumb()

    def _update_background_thumb(self):
        """左下角「背景预览」：画所选背景的缩略图；无背景时显示灰字。"""
        canvas = getattr(self, "bg_thumb", None)
        if canvas is None:
            return
        canvas.delete("all")
        self._bg_thumb_photo = None
        image = self.background_image
        if not image:
            canvas.create_text(BG_THUMB_W // 2, BG_THUMB_H // 2,
                               text="不带背景", fill="#999999")
            return
        try:
            with Image.open(image) as img:
                copy = img.copy()
            if copy.mode not in ("RGB", "RGBA"):
                copy = copy.convert("RGBA")
            copy.thumbnail((BG_THUMB_W - 6, BG_THUMB_H - 6))
            photo = ImageTk.PhotoImage(copy)
            self._bg_thumb_photo = photo      # 必须留引用，否则被回收后画布空白
            canvas.create_image(BG_THUMB_W // 2, BG_THUMB_H // 2, image=photo)
        except Exception as exc:
            log.warning("背景缩略图读取失败：%s（%s）", image, exc)
            canvas.create_text(BG_THUMB_W // 2, BG_THUMB_H // 2,
                               text="图片读不出", fill="#c62828")

    def _on_background_selected(self, _event=None):
        self._sync_background_choice()
        if self.no_background:
            self.status_var.set("背景：不添加背景图（导出的 DOCX/PDF 都不带背景）")
            return
        image = self.background_image
        self.cfg.set("template", "background_image", image, save=True)
        log.info("背景图：%s", image)
        self.status_var.set("背景图：%s（已记为默认，下次启动仍用它）" % image)

    def _browse_background(self):
        """浏览选一张图 → 复制进背景目录 → 下拉里直接可见并选中。"""
        init_dir = (os.path.dirname(self.background_image)
                    if self.background_image else self.cfg.background_dir())
        path = filedialog.askopenfilename(
            title="选择背景图（会复制到背景目录）",
            initialdir=init_dir if os.path.isdir(init_dir) else get_app_dir(),
            filetypes=[("图片", "*.png *.jpg *.jpeg *.bmp *.gif *.tif *.tiff"),
                       ("所有文件", "*.*")],
        )
        if not path:
            self.status_var.set("已取消选择背景图，背景保持不变")
            return
        try:
            target = template_manager.import_image(path, self.cfg.background_dir())
        except Exception as exc:
            messagebox.showerror("背景图不可用", str(exc), parent=self.root)
            return
        self.cfg.set("template", "background_image", target, save=True)
        self.refresh_backgrounds()
        self.bg_var.set(self._bg_default_label or BG_NONE_LABEL)
        self._sync_background_choice()
        log.info("背景图已导入：%s", target)
        self.status_var.set("背景图已导入背景目录并选用：%s" % os.path.basename(target))

    # ------------------------------------------------------------ 印章
    def refresh_seals(self):
        """印章下拉＝印章目录里的图片（可直接点选），首项是「（无印章）」。
        配置里记着的那张如果就在列表中，就直接是选中项，不再另加「默认项」条目。"""
        images = template_manager.list_images(self.cfg.seal_dir())
        saved = (self.cfg.get("seal", "image", "") or "").strip()
        names = [SEAL_NONE_LABEL]
        self._seal_paths = {SEAL_NONE_LABEL: None}
        self._seal_default_label = None
        saved_key = (os.path.normcase(os.path.abspath(saved)) if saved else "")
        for path in images:
            label = os.path.basename(path)
            if label in self._seal_paths:
                stem, ext = os.path.splitext(label)
                index = 2
                while "%s(%d)%s" % (stem, index, ext) in self._seal_paths:
                    index += 1
                label = "%s(%d)%s" % (stem, index, ext)
            if saved_key and os.path.normcase(os.path.abspath(path)) == saved_key:
                self._seal_default_label = label
            names.append(label)
            self._seal_paths[label] = path
        self.seal_cb["values"] = names
        if self.seal_var.get() not in names:
            # 首次填充：配置里记着「带印章」且那张在列表里，就停在它上面
            keep = self._seal_default_label or SEAL_NONE_LABEL
            self.seal_var.set(keep if self.cfg.seal_enabled() else SEAL_NONE_LABEL)
        self._sync_seal_choice()

    def _sync_seal_choice(self):
        """按当前下拉项确定：是否盖章 + 用哪张图。"""
        label = self.seal_var.get()
        self.seal_image = None if label == SEAL_NONE_LABEL else self._seal_paths.get(label)
        self.no_seal = not self.seal_image

    def _on_seal_selected(self, _event=None):
        self._sync_seal_choice()
        values = {("seal", "enabled"): "false" if self.no_seal else "true"}
        if self.seal_image:          # 下拉里直接点的图也记成默认印章，下次启动仍用它
            values[("seal", "image")] = self.seal_image
        self.cfg.update(values)
        if self.no_seal:
            self.status_var.set("印章：不盖章（导出的 DOCX / PDF 与打印都不带印章）")
        else:
            self.status_var.set("印章：%s（预览里拖动能改位置，大小 %gmm）"
                                % (self.seal_image, self.cfg.seal_size_mm()))

    def _browse_seal(self):
        """浏览选一张印章图 → 复制进印章目录 → 下拉里直接可见并选中。"""
        init_dir = (os.path.dirname(self.seal_image)
                    if self.seal_image else self.cfg.seal_dir())
        path = filedialog.askopenfilename(
            title="选择印章图（会复制到印章目录）",
            initialdir=init_dir if os.path.isdir(init_dir) else get_app_dir(),
            filetypes=[("图片", "*.png *.jpg *.jpeg *.bmp *.gif *.tif *.tiff"),
                       ("所有文件", "*.*")],
        )
        if not path:
            self.status_var.set("已取消选择印章图，印章保持不变")
            return
        try:
            target = template_manager.import_image(path, self.cfg.seal_dir())
        except Exception as exc:
            messagebox.showerror("印章图不可用", str(exc), parent=self.root)
            return
        self.cfg.update({("seal", "image"): target, ("seal", "enabled"): "true"})
        self.refresh_seals()
        self.seal_var.set(self._seal_default_label or SEAL_NONE_LABEL)
        self._sync_seal_choice()
        log.info("印章图已导入：%s", target)
        self.status_var.set("印章图已导入印章目录并选用：%s（预览里可拖动位置，大小 %gmm）"
                            % (os.path.basename(target), self.cfg.seal_size_mm()))

    def _on_preview_closed(self, event=None):
        """预览里「添加背景…」与拖动印章都会改配置，关窗后让下拉跟上。"""
        try:
            if event is not None and event.widget is not self._preview_win:
                return
        except Exception:
            pass
        self.refresh_backgrounds()
        self.bg_var.set(self._bg_default_label or BG_NONE_LABEL)
        self._sync_background_choice()

        # 预览里可能换了印章、拖动过位置或关掉了印章：按配置恢复下拉选中项
        self.refresh_seals()
        self.seal_var.set(self._seal_default_label if self.cfg.seal_enabled()
                          and self._seal_default_label else SEAL_NONE_LABEL)
        self._sync_seal_choice()

    def _current_orientation(self):
        return ORIENTATION_BY_LABEL.get(self.orient_var.get(), "landscape")

    def _on_orientation_selected(self, _event=None):
        orientation = self._current_orientation()
        self.cfg.set("page", "orientation", orientation, save=True)
        switched = self._auto_pick_bundled_template(orientation)
        self.scan_current_template()
        label = ORIENTATION_LABELS.get(orientation, orientation)
        if not self.template_path:
            self.status_var.set("页面方向已设为%s（默认横向），请先选择模板" % label)
        elif switched:
            self.status_var.set("已切换到内置%s模板：%s" % (label, switched))

    def _auto_pick_bundled_template(self, orientation):
        """当前用的是内置模板且方向不符时，自动换成同方向的内置模板。"""
        if not self.template_path or not template_manager.is_bundled_template(self.template_path):
            return None
        if template_manager.template_orientation(self.template_path) == orientation:
            return None
        name = template_manager.bundled_name_for(orientation)
        if not name:
            return None
        target = os.path.join(os.path.dirname(self.template_path), name)
        if not os.path.isfile(target):
            return None
        self.template_path = target
        self.template_var.set(name)
        self._save_template_choice(name, target)
        log.info("方向切换联动模板：%s", target)
        return name

    def _save_template_choice(self, name, path=None):
        """记录当前模板：既保存文件名，也保存完整路径，供下次启动直接恢复。"""
        try:
            self.cfg.set("template", "default_template", name, save=True)
            if path:
                self.cfg.set("template", "last_template", path, save=True)
        except Exception as exc:
            log.warning("保存默认模板失败：%s", exc)

    # ------------------------------------------------------------ 模板
    def _on_template_selected(self, _event=None):
        name = self.template_var.get()
        for path in self.templates:
            if os.path.basename(path) == name:
                self.template_path = path
                break
        if self.template_path:
            self._save_template_choice(os.path.basename(self.template_path),
                                      self.template_path)
        self.scan_current_template()

    def upload_template(self):
        path = filedialog.askopenfilename(
            title="选择 Word 模板（.docx）",
            initialdir=self.cfg.template_dir(),
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
        )
        if not path:
            return
        try:
            target = template_manager.import_template(path, self.cfg.template_dir())
        except Exception as exc:
            messagebox.showerror("上传失败", str(exc), parent=self.root)
            return
        self.refresh_templates(select_path=target)
        self._save_template_choice(os.path.basename(target), target)
        self.scan_current_template()
        self.status_var.set("已上传模板：%s" % os.path.basename(target))

    def scan_current_template(self):
        if not self.template_path or not os.path.isfile(self.template_path):
            self.placeholders = []
            self.mapping = {}
            self.status_var.set("未选择模板，请先上传或选择 Word 模板")
            return
        try:
            tokens = template_manager.scan_placeholders(self.template_path)
        except Exception as exc:
            messagebox.showerror("扫描失败",
                                 "无法读取模板：%s\n请确认是有效的 .docx 文件。" % exc,
                                 parent=self.root)
            return

        saved = {}
        try:
            saved = json.loads(self.cfg.get("placeholder", "mapping_json", "{}") or "{}")
        except Exception:
            saved = {}

        self.placeholders = tokens
        self.mapping = {}
        for token in tokens:
            self.mapping[token] = self._resolve_mapping(token, saved.get(token))
        self._refresh_mapping_tree()

        message = "模板占位符：%s" % ("、".join(tokens) if tokens else "未发现 {{占位符}}")
        orientation = self._current_orientation()
        label = ORIENTATION_LABELS.get(orientation, orientation)
        matched, actual, target = template_manager.check_page_spec(
            self.template_path, self.cfg.get("page", "spec", "std_16k"),
            orientation=orientation)
        if matched:
            message += "｜页面 %s×%smm（%s 16K 正确）" % (actual[0], actual[1], label)
        else:
            message += ("｜模板 %s×%smm，输出按%s %s×%smm（生成时自动调整页面）"
                        % (actual[0], actual[1], label, target[0], target[1]))
        if not tokens:
            message += "｜提示：模板里需要写 {{姓名}} {{奖项}} 等占位符"
        self.status_var.set(message)
        self._save_mapping()

    def _rescan_placeholders(self, _event=None):
        """F5：模板文件在外部改过（没换模板）时重扫一遍占位符。"""
        if not self.template_path:
            self.status_var.set("还没有选模板，先在下拉里选一个 Word 模板")
            return "break"
        self.scan_current_template()
        self.status_var.set("%s｜已按 F5 重新扫描" % self.status_var.get())
        return "break"

    def _resolve_mapping(self, token, saved_value):
        """决定占位符对应哪一列：上次保存的有效就用，否则按「同名」自动匹配。"""
        kind, name = mapping_target(saved_value)
        if kind == "field" and name in MAP_FIELDS:
            return MAP_FIELD_PREFIX + name
        if kind == "col" and name:
            if not self.excel_headers or name in self.excel_headers:
                return MAP_COL_PREFIX + name
            # 表格里已经没有这一列 → 落到自动匹配
        return self._auto_target(token)

    def _auto_target(self, token):
        """默认对应：占位符名与名单表头同名就对上（一致映射）。

        没有同名列时，命名相近的列（获奖人 ↔ 姓名、荣誉称号 ↔ 奖项）先顶上，
        界面上标红提示「名称不一致」；再不行才落到日期 / 颁发单位的内置默认。
        """
        norm = _norm_name(token)
        for header in self.excel_headers:
            if norm and _norm_name(header) == norm:
                return MAP_COL_PREFIX + header
        field = alias_field(token)
        if field and self.field_map:
            header = self.field_map.get(field)
            if header and header in self.excel_headers and _norm_name(header) != norm:
                return MAP_COL_PREFIX + header
        if field in SPECIAL_FIELDS:
            return MAP_FIELD_PREFIX + field
        if field == "issuer":
            return MAP_FIELD_PREFIX + "issuer"
        return ""

    def _mapping_options(self):
        """「对应字段」可选值：日期类内置、已导入表格的每一列、内置字段兜底。"""
        opts = [("", "（未映射）"), None,
                (MAP_FIELD_PREFIX + "date", "日期（年月日合成，如 2026年5月1日）"),
                (MAP_FIELD_PREFIX + "year", "年（从日期列取）"),
                (MAP_FIELD_PREFIX + "month", "月（从日期列取）"),
                (MAP_FIELD_PREFIX + "day", "日（从日期列取）")]
        if self.excel_headers:
            opts.append(None)
            for header in self.excel_headers:
                opts.append((MAP_COL_PREFIX + header, "列：%s" % header))
            opts.append(None)
            for field in ("name", "award", "class"):
                opts.append((MAP_FIELD_PREFIX + field,
                             "按表头自动识别：%s" % FIELD_LABELS.get(field, field)))
            opts.append((MAP_FIELD_PREFIX + "issuer",
                         "颁发单位（表格没有这一列时用默认值）"))
        else:
            opts.append(None)
            for field in ("name", "award", "class", "issuer"):
                opts.append((MAP_FIELD_PREFIX + field, FIELD_LABELS.get(field, field)))
        return opts

    def _mapping_label(self, value):
        kind, name = mapping_target(value)
        if kind is None:
            return "（未映射）"
        if kind == "col":
            if self.excel_headers and name not in self.excel_headers:
                return "列：%s（当前表格里没有）" % name
            return "列：%s" % name
        if name == "date":
            return "日期（年月日合成）"
        if name in ("year", "month", "day"):
            return {"year": "年", "month": "月", "day": "日"}[name]
        return FIELD_LABELS.get(name, name)

    def _mapping_state(self, token):
        """映射状态：ok=表头与占位符同名，warn=不一致/没这一列，none=还没导名单。"""
        if not self.excel_headers:
            return "none"
        kind, name = mapping_target(self.mapping.get(token))
        if kind == "col":
            if name in self.excel_headers and _norm_name(name) == _norm_name(token):
                return "ok"
            return "warn"
        if kind == "field":
            label = FIELD_LABELS.get(name, name)
            if _norm_name(label) == _norm_name(token):
                return "ok"
            if name in SPECIAL_FIELDS and alias_field(token) == name:
                return "ok"
            if name == "issuer" and alias_field(token) == "issuer":
                return "ok"
            return "warn"
        return "warn"

    def _mapping_label_short(self, token):
        """映射表「名单字段」那行显示的文字：列名 / 内置字段名 /（未映射）。"""
        kind, name = mapping_target(self.mapping.get(token))
        if kind == "col":
            if self.excel_headers and name not in self.excel_headers:
                return "%s（名单无此列）" % name
            return name
        if kind == "field":
            if name == "date":
                return "日期（年月日）"
            if name in ("year", "month", "day"):
                return {"year": "年", "month": "月", "day": "日"}[name]
            return FIELD_LABELS.get(name, name)
        return "（未映射）"

    def _refresh_mapping_tree(self):
        """一个占位符一列：上行「模板占位符」{{xx}}，下行「名单标题」对应文字。"""
        for widget in self.map_grid.winfo_children():
            widget.destroy()
        self.map_cells = {}
        self._map_drag = None

        cell_opts = dict(anchor="center", justify="center", padx=8, pady=6,
                         relief="flat", bd=0,
                         highlightthickness=1, highlightbackground=MAP_GRID_COLOR,
                         highlightcolor=MAP_GRID_COLOR,
                         font=("Microsoft YaHei UI", 9))
        tk.Label(self.map_grid, text="模板占位符", background="#f2f2f2",
                 foreground="#333333", **cell_opts).grid(row=0, column=0, sticky="nsew")
        tk.Label(self.map_grid, text="名单标题", background="#f2f2f2",
                 foreground="#333333", **cell_opts).grid(row=1, column=0, sticky="nsew")
        self.map_grid.columnconfigure(0, minsize=110)
        # 上行占位符保持紧凑，下行「名单标题」那行高一点，长表头名不挤
        self.map_grid.rowconfigure(0, minsize=30)
        self.map_grid.rowconfigure(1, minsize=38)

        if not self.placeholders:
            tk.Label(self.map_grid, text="（当前模板里没扫到 {{占位符}}）",
                     background="#ffffff", foreground=MAP_NONE_COLOR,
                     **cell_opts).grid(row=0, column=1, rowspan=2, sticky="nsew")
            return

        for column, token in enumerate(self.placeholders, start=1):
            state = self._mapping_state(token)
            color = {"ok": MAP_OK_COLOR, "warn": MAP_WARN_COLOR,
                     "none": MAP_NONE_COLOR}.get(state, MAP_NONE_COLOR)
            top = tk.Label(self.map_grid, text="{{%s}}" % token,
                           background="#ffffff", foreground=color,
                           font=("Microsoft YaHei UI", 9, "bold"),
                           **{k: v for k, v in cell_opts.items() if k != "font"})
            top.grid(row=0, column=column, sticky="nsew")
            bottom = tk.Label(self.map_grid, text=self._mapping_label_short(token),
                              background="#ffffff", foreground=color, **cell_opts)
            bottom.grid(row=1, column=column, sticky="nsew")
            for widget in (top, bottom):
                widget.bind("<Button-3>",
                            lambda event, t=token: self._on_mapping_right_click(event, t))
                widget.bind("<Motion>", self._map_hover_cursor)
                widget.bind("<Button-1>",
                            lambda event, w=widget: self._map_resize_begin(event, w))
                widget.bind("<B1-Motion>", self._map_resize_drag)
                widget.bind("<ButtonRelease-1>", self._map_resize_end)
            self.map_grid.columnconfigure(column, minsize=130, weight=1)
            self.map_cells[token] = (top, bottom)

        self._apply_map_widths()

    # --- 映射表列宽拖动 ---------------------------------------------------
    def _map_column_widths(self):
        """当前每一列的宽度：{列号: 宽度}，按控件实测宽度算（未显示时退回请求宽度）。"""
        widths = {}
        for widget in self.map_grid.winfo_children():
            try:
                info = widget.grid_info()
            except tk.TclError:
                continue
            if not info:
                continue
            index = int(info.get("column", 0))
            width = max(widget.winfo_width(), widget.winfo_reqwidth())
            widths[index] = max(widths.get(index, 0), width)
        return widths

    def _apply_map_widths(self):
        """把 self._map_widths 里记下的列宽套到网格上（没记过的列保持自适应）。"""
        for index, width in getattr(self, "_map_widths", {}).items():
            if index < self.map_grid.grid_size()[0]:
                self.map_grid.columnconfigure(index, minsize=width, weight=0)
        if getattr(self, "_map_widths", None):
            self.map_canvas.configure(scrollregion=self.map_canvas.bbox("all"))

    def _map_hover_cursor(self, event):
        """鼠标移到格子右边缘时变成左右拖动指针。"""
        widget = event.widget
        near_edge = event.x >= widget.winfo_width() - 6
        widget.configure(cursor="sb_h_double_arrow" if near_edge else "")

    def _map_resize_begin(self, event, widget):
        """在格子右边缘按下：记下起始位置和这一列的当前宽度。"""
        if event.x < widget.winfo_width() - 6:
            return None
        widths = self._map_column_widths()
        self._map_widths = dict(getattr(self, "_map_widths", {}))
        self._map_widths.update(widths)
        index = int(widget.grid_info().get("column", 0))
        self._map_drag = {"index": index, "x0": event.x_root,
                          "w0": self._map_widths.get(index, 110)}
        return "break"

    def _map_resize_drag(self, event):
        """按住右边缘左右拖：实时改列宽，并更新横向滚动范围。"""
        drag = getattr(self, "_map_drag", None)
        if not drag:
            return None
        index = drag["index"]
        width = max(60, int(drag["w0"] + event.x_root - drag["x0"]))
        self._map_widths[index] = width
        self.map_grid.columnconfigure(index, minsize=width, weight=0)
        self.map_canvas.configure(scrollregion=self.map_canvas.bbox("all"))
        return "break"

    def _map_resize_end(self, event):
        drag = getattr(self, "_map_drag", None)
        self._map_drag = None
        if drag:
            width = getattr(self, "_map_widths", {}).get(drag["index"])
            if width:
                self.status_var.set(
                    "映射表列宽已调为 %d 像素（重新导入名单也保留）" % width)
        return None

    def _column_for_field(self, field):
        """规范字段能对到表格里具体某一列时返回 c:列名（日期类保持内置格式）。"""
        if field in SPECIAL_FIELDS or not self.field_map:
            return ""
        header = self.field_map.get(field)
        if header and header in self.excel_headers:
            return MAP_COL_PREFIX + header
        return ""

    def _auto_fill_mapping(self):
        """导入表格后按表头对齐：未映射、列已不存在、或只写了内置字段的，都落到具体列。"""
        if not self.placeholders:
            return 0
        changed = 0
        for token in self.placeholders:
            current = self.mapping.get(token) or ""
            kind, name = mapping_target(current)
            if kind == "col" and name in self.excel_headers:
                continue
            if kind == "field":
                target = self._column_for_field(name)
                if target and target != current:
                    self.mapping[token] = target
                    changed += 1
                continue                     # 日期类/对不上列的，保留内置字段
            target = self._auto_target(token)
            if target != current:            # 包括「原来那列没了 → 清空」
                self.mapping[token] = target
                changed += 1
        if changed:
            self._refresh_mapping_tree()
            self._save_mapping()
        return changed

    def _save_mapping(self):
        try:
            self.cfg.set("placeholder", "mapping_json",
                         json.dumps(self.mapping, ensure_ascii=False), save=True)
        except Exception as exc:
            log.warning("保存映射失败：%s", exc)

    def export_excel_template(self):
        """按当前模板的占位符生成可导入的 Excel 名单模板。"""
        if not self.template_path or not os.path.isfile(self.template_path):
            messagebox.showwarning("无法导出", "请先选择或上传一个 Word 模板。",
                                   parent=self.root)
            return
        if not self.placeholders:
            self.scan_current_template()
        if not self.placeholders:
            messagebox.showwarning(
                "无法导出",
                "当前模板里没有扫描到 {{占位符}}。\n"
                "请先在模板里写上 {{姓名}} {{奖项}} 等内容，保存后在主界面按 F5 重新扫描。",
                parent=self.root)
            return

        # 列＝模板里的占位符，一个不多一个不少（表头文字就是占位符名，导入后天然同名）
        columns = []
        seen = set()
        for token in self.placeholders:
            if token in seen:
                continue
            seen.add(token)
            columns.append((token, excel_parser.field_for_header(token) or "", token))

        notes = ["表头就是模板里的占位符名，导入后与占位符一一同名（映射表全绿）。",
                 "模板里改占位符名后，可右键映射行指到名单里的任意一列。"]

        stem = os.path.splitext(os.path.basename(self.template_path))[0]
        default_name = "导入模板_%s.xlsx" % stem
        path = filedialog.asksaveasfilename(
            parent=self.root, title="导出 Excel 导入模板",
            initialdir=self.cfg.export_dir(), initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel 工作簿", "*.xlsx")])
        if not path:
            return
        self.cfg.remember_export_dir(path)
        try:
            excel_template.build_template(
                path, columns, notes=notes, source_template=self.template_path)
        except PermissionError:
            messagebox.showerror("导出失败",
                                 "目标文件正被 Excel/WPS 占用，请关闭后重试：\n%s" % path,
                                 parent=self.root)
            return
        except Exception as exc:
            log.exception("生成 Excel 模板失败")
            messagebox.showerror("导出失败", "生成 Excel 模板时出错：\n%s" % exc,
                                 parent=self.root)
            return

        heads = "、".join(label for label, _f, _t in columns)
        detail = "列：%s" % heads
        self.status_var.set("已导出 Excel 模板：%s" % path)
        messagebox.showinfo(
            "已导出",
            "已按模板占位符生成导入模板：\n%s\n\n%s\n\n"
            "第 1 行表头就是占位符名，请勿改名；第 2 行起填写名单，"
            "再用「导入 Excel 名单」选这个文件即可。" % (path, detail),
            parent=self.root)

    def _mapping_menu(self, token):
        """构造「名单字段」的候选菜单：恢复同名 + 已导入表格的每一列 + 内置字段。"""
        current = normalize_mapping(self.mapping.get(token))
        menu = tk.Menu(self.root, tearoff=0,
                       font=("Microsoft YaHei UI", 9))
        same = next((MAP_COL_PREFIX + h for h in self.excel_headers
                     if _norm_name(h) == _norm_name(token)), "")
        if same and same != current:
            menu.add_command(
                label="恢复与占位符同名（%s）" % same[len(MAP_COL_PREFIX):],
                command=lambda: self._set_mapping(token, same))
            menu.add_separator()
        for item in self._mapping_options():
            if item is None:
                menu.add_separator()
                continue
            value, label = item
            menu.add_command(label=("　%s" % label if value != current
                                    else "%s　✓" % label),
                             command=lambda v=value: self._set_mapping(token, v))
        return menu

    def _on_mapping_right_click(self, event, token):
        """右键某个占位符那一列（上行或下行都行）→ 选名单里的列，同名那条自动打 ✓。"""
        if token not in self.mapping:
            return
        menu = self._mapping_menu(token)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _set_mapping(self, token, value):
        self.mapping[token] = value
        self._refresh_mapping_tree()
        self._save_mapping()
        state = self._mapping_state(token)
        note = {"ok": "名称一致", "warn": "名称不同，导出按这一列取值",
                "none": ""}.get(state, "")
        self.status_var.set("{{%s}} ← %s%s"
                            % (token, self._mapping_label(value),
                               ("（%s）" % note) if note else ""))

    # ------------------------------------------------------------ 数据
    def import_excel(self):
        path = filedialog.askopenfilename(
            title="导入 Excel 名单",
            initialdir=self.cfg.excel_dir(),
            filetypes=[("Excel / CSV", "*.xlsx *.xls *.csv"),
                       ("Excel 2007+", "*.xlsx"),
                       ("Excel 97-2003", "*.xls"),
                       ("CSV", "*.csv"),
                       ("所有文件", "*.*")],
        )
        if not path:
            return
        # 最后选的目录就是新的默认导入目录（写回 [paths] excel_dir）
        self.cfg.remember_excel_dir(path)
        self._load_excel(path, title="导入")

    def _load_excel(self, path, title="导入"):
        """解析并填充名单；导入按钮与「加载示例」共用这套流程。

        导入不再按固定必填列卡人：列名由模板占位符决定，缺列在映射表里标红，
        右键指定或改表头即可。
        """
        try:
            result = excel_parser.parse_excel(path, required_fields=())
        except excel_parser.ParseError as exc:
            messagebox.showerror("%s失败" % title, str(exc), parent=self.root)
            self.status_var.set("%s失败：%s" % (title, exc))
            return False
        except Exception as exc:
            log.exception("%s异常", title)
            messagebox.showerror("%s失败" % title, "读取文件时出错：%s" % exc,
                                 parent=self.root)
            return False

        self.parse_result = result
        self.field_map = result.detected
        self.excel_headers = list(result.headers)
        self._fill_data_tree(result.headers, result.rows)
        remapped = self._auto_fill_mapping()
        self._refresh_mapping_tree()          # 表头换了，红绿状态要重算
        date_covered = "date" in result.detected
        missing = [FIELD_LABELS[f] for f in ("issuer", "year", "month", "day")
                   if f not in result.detected
                   and not (date_covered and f in ("year", "month", "day"))]
        text = "已%s %d 条数据" % (title, result.record_count)
        if result.skipped_rows:
            text += "，跳过 %d 行空白/合计行" % result.skipped_rows
        if remapped:
            text += "，已按表头匹配 %d 个占位符" % remapped
        if missing:
            text += "；未识别列 %s，将使用默认值" % "、".join(missing)
        if "issuer" not in result.detected:
            text += "（颁发单位用「%s」）" % (
                self.cfg.get("template", "default_issuer",
                             excel_parser.DEFAULT_ISSUER) or excel_parser.DEFAULT_ISSUER)
        text += "（%s）" % os.path.basename(path)
        self.status_var.set(text)
        log.info(text)
        return True

    def _fill_data_tree(self, headers, rows):
        self.data_tree.delete(*self.data_tree.get_children())
        self.data_tree["columns"] = headers
        for header in headers:
            self.data_tree.heading(header, text=header)
            width = 120 if header not in ("姓名", "奖项", "颁发单位") else 160
            self.data_tree.column(header, width=width, anchor="w")
        for index, row in enumerate(rows):
            values = [row.get(h, "") for h in headers]
            self.data_tree.insert("", tk.END, iid=str(index), values=values)
        self.count_var.set("数据：%d 条" % len(rows))

    def load_sample(self):
        """加载示例名单：程序目录 示例\\示例名单.xlsx 优先，其次 EXE 内置的那份。"""
        path = find_sample_list()
        if not os.path.isfile(path):
            messagebox.showwarning(
                "找不到示例名单",
                "未找到示例名单文件：\n%s\n\n"
                "请把 示例\\示例名单.xlsx 放到程序目录下，或用「导入 Excel 名单」自选文件。"
                % path, parent=self.root)
            self.status_var.set("未找到 示例\\示例名单.xlsx")
            return
        self._load_excel(path, title="加载示例")

    def open_export_dir(self):
        """打开上次导出的位置（还没导出过就是默认导出位置），目录不存在时先建好再开。"""
        target = self.cfg.export_dir()
        try:
            if not os.path.isdir(target):
                os.makedirs(target, exist_ok=True)
            os.startfile(target)
            self.status_var.set("已打开导出目录：%s" % target)
        except Exception as exc:
            messagebox.showwarning(
                "打不开导出目录",
                "%s\n\n导出目录：%s\n可在「配置 → 默认参数设置 → 路径 → 默认导出位置」里改。"
                % (exc, target), parent=self.root)

    def clear_data(self):
        self.parse_result = None
        self.field_map = {}
        self.excel_headers = []
        self._refresh_mapping_tree()          # 列名没了，映射列恢复成内置字段/未映射
        self.data_tree.delete(*self.data_tree.get_children())
        self.data_tree["columns"] = ()
        self.count_var.set("数据：0 条")
        self.status_var.set("已清空名单数据")

    def _records(self):
        if not self.parse_result or not self.parse_result.rows:
            return []
        return excel_parser.rows_to_records(
            self.parse_result.rows, self.field_map,
            default_issuer=self.cfg.get("template", "default_issuer",
                                        excel_parser.DEFAULT_ISSUER))

    # ------------------------------------------------------------ 生成参数
    def _generator_kwargs(self):
        template_cfg = self.cfg
        force_font = template_cfg.get_bool("template", "force_font", False)
        seal_on = (not self.no_seal) and bool(
            self.seal_image and os.path.isfile(self.seal_image))
        return dict(
            with_background=not self.no_background,   # 「无背景」选中就不带背景
            placeholder_map=self.mapping,
            background_image=self.background_image,
            page_spec=template_cfg.get("page", "spec", "std_16k"),
            orientation=self._current_orientation(),
            font_name=template_cfg.get("template", "font_name", "宋体") if force_font else None,
            font_size=template_cfg.get("template", "font_size", "16") if force_font else None,
            with_seal=seal_on,                        # 「无印章」选中就不盖章
            seal_image=self.seal_image if seal_on else None,
            seal_pos=template_cfg.seal_position(),
            seal_size_mm=template_cfg.seal_size_mm(),
        )

    def _check_ready(self):
        if not self.template_path or not os.path.isfile(self.template_path):
            messagebox.showwarning("缺少模板", "请先选择或上传 Word 模板。", parent=self.root)
            return False
        if not self.parse_result or not self.parse_result.rows:
            messagebox.showwarning("缺少数据",
                                   "请先导入 Excel 名单，或点击「加载示例数据」。",
                                   parent=self.root)
            return False
        unmapped = [t for t, f in self.mapping.items() if not f]
        if unmapped:
            ok = messagebox.askyesno(
                "存在未映射占位符",
                "以下占位符未对应任何字段，导出时只保留文字（去掉 {{ }}）：\n\n%s\n\n是否继续？"
                % "、".join("{{%s}}" % t for t in unmapped),
                parent=self.root)
            if not ok:
                return False
        return True

    # ------------------------------------------------------------ 预览
    def preview(self):
        """用当前模板和选中（或第一条）记录生成预览，不需要先保存文件。"""
        if not self._license_allows():
            return self._warn_license_blocked()
        if not self._check_ready():
            return
        records = self._records()
        if not records:
            messagebox.showwarning("缺少数据", "请先导入 Excel 名单，或点击「加载示例数据」。",
                                   parent=self.root)
            return
        index = 0
        selection = self.data_tree.selection()
        if selection:
            try:
                index = self.data_tree.index(selection[0])
            except Exception:
                index = 0
        index = max(0, min(index, len(records) - 1))

        if self._preview_win is not None and self._preview_win.winfo_exists():
            self._preview_win.destroy()
        self._preview_win = PreviewWindow(
            self.root, self.cfg, self.template_path, records,
            self._generator_kwargs(), start_index=index)
        self._preview_win.bind("<Destroy>", self._on_preview_closed, add="+")
        self.status_var.set("正在打开打印预览（第 %d 条，共 %d 条）…" % (index + 1, len(records)))

    # ------------------------------------------------------------ 导出 DOCX
    def export_docx(self):
        if not self._license_allows():
            return self._warn_license_blocked()
        if not self._check_ready():
            return
        default_name = word_generator.default_output_name()
        path = filedialog.asksaveasfilename(
            title="导出 DOCX",
            initialdir=self.cfg.export_dir(),
            initialfile=default_name,
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx")],
        )
        if not path:
            return
        self.cfg.remember_export_dir(path)
        records = self._records()
        kwargs = self._generator_kwargs()
        template = self.template_path
        with_bg_text = "带背景" if kwargs["with_background"] else "不带背景"
        seal_text = "带印章" if kwargs["with_seal"] else "无印章"

        def work():
            return word_generator.create_certificate_doc(
                records, template, path, **kwargs)

        self._run_async(
            work,
            on_success=lambda result: self._after_docx(result),
            busy="正在生成 DOCX（%d 页，%s，%s）…" % (len(records), with_bg_text, seal_text),
        )

    def _after_docx(self, result):
        warnings = result.warning_text()
        message = "已生成 %d 页 DOCX（%s %s×%smm）：\n%s" % (
            result.pages, ORIENTATION_LABELS.get(result.orientation, ""),
            result.page_mm[0], result.page_mm[1], result.path)
        if warnings:
            message += "\n\n提示：%s" % warnings
        messagebox.showinfo("导出完成", message, parent=self.root)
        self.status_var.set("DOCX 已生成：%s（%d 页，%s %s×%smm，%s，%s）" % (
            os.path.basename(result.path), result.pages,
            ORIENTATION_LABELS.get(result.orientation, ""),
            result.page_mm[0], result.page_mm[1],
            "带背景" if result.has_background else "无背景",
            "带印章" if result.has_seal else "无印章"))

    # ------------------------------------------------------------ 导出 PDF
    def export_pdf(self):
        if not self._license_allows():
            return self._warn_license_blocked()
        if not self._check_wps_ready():
            return
        if not self._check_ready():
            return

        records = self._records()
        # 先问：合并成一个 PDF，还是每位学生一个（下次默认用这次选的）
        mode = pdf_mode_dialog.ask_mode(self.root, current=self.cfg.pdf_mode(),
                                        count=len(records))
        if not mode:
            return
        if mode != self.cfg.pdf_mode():
            self.cfg.update({("export", "pdf_mode"): mode})

        stem = os.path.splitext(word_generator.default_output_name())[0]
        if mode == pdf_export.MODE_SPLIT:
            target_dir = filedialog.askdirectory(
                title="选择 PDF 输出文件夹（每位学生一个文件）",
                initialdir=self.cfg.export_dir(), mustexist=False)
            if not target_dir:
                return
            self.cfg.remember_export_dir(os.path.join(target_dir, "x.pdf"))
            self._export_pdf_split(records, target_dir, stem)
            return

        path = filedialog.asksaveasfilename(
            title="导出 PDF",
            initialdir=self.cfg.export_dir(),
            initialfile=stem + ".pdf",
            defaultextension=".pdf",
            filetypes=[("PDF 文件", "*.pdf")],
        )
        if not path:
            return
        self.cfg.remember_export_dir(path)
        self._export_pdf_merged(records, path, stem)

    def _export_pdf_merged(self, records, path, stem):
        kwargs = self._generator_kwargs()
        template = self.template_path
        keep_temp = self.cfg.get_bool("print", "keep_temp", False)
        delay = self.cfg.get_int("wps", "task_delay_ms", 500)

        def work():
            temp_dir = get_temp_dir()
            temp_docx = os.path.join(temp_dir, stem + "_tmp.docx")
            word_generator.create_certificate_doc(records, template, temp_docx, **kwargs)
            try:
                pdfs = wps_engine.convert_docx_to_pdf(temp_docx, temp_dir, delay)
                produced = pdfs[0]
                target_dir = os.path.dirname(os.path.abspath(path))
                os.makedirs(target_dir, exist_ok=True)
                if os.path.exists(path):
                    os.remove(path)
                shutil.move(produced, path)
                try:
                    pages = pdf_export.pdf_page_count(path)
                except Exception:      # noqa: BLE001 数不出页数不影响导出
                    pages = len(records)
                return {"path": path, "pages": pages, "records": len(records),
                        "temp": temp_docx}
            finally:
                if not keep_temp:
                    for leftover in (temp_docx,
                                     os.path.splitext(temp_docx)[0] + ".pdf"):
                        try:
                            if os.path.exists(leftover):
                                os.remove(leftover)
                        except Exception:
                            pass
                else:
                    log.info("保留临时文件：%s", temp_docx)

        self._run_async(
            work,
            on_success=self._after_pdf,
            busy="正在通过 WPS 转换 PDF（%d 页，合并成一个文件）…" % len(records),
        )

    def _export_pdf_split(self, records, target_dir, stem):
        """每位学生一个 PDF：先按合并流程出 1 份 PDF，再按页拆开，只调一次 WPS。"""
        kwargs = self._generator_kwargs()
        template = self.template_path
        keep_temp = self.cfg.get_bool("print", "keep_temp", False)
        delay = self.cfg.get_int("wps", "task_delay_ms", 500)
        stems = pdf_export.student_stems(records, prefix=self._pdf_prefix())

        def work():
            temp_dir = get_temp_dir()
            temp_docx = os.path.join(temp_dir, stem + "_split.docx")
            word_generator.create_certificate_doc(records, template, temp_docx, **kwargs)
            temp_paths = [temp_docx]
            try:
                pdfs = wps_engine.convert_docx_to_pdf(temp_docx, temp_dir, delay)
                temp_paths.append(pdfs[0])
                try:
                    paths = pdf_export.split_pdf(pdfs[0], target_dir, stems)
                    how = "按页拆分"
                except pdf_export.PageCountMismatch as exc:
                    # 模板一页放不下一个人时不能按页切，改为每人单独生成再批量转换
                    log.warning("按页拆分失败，改为逐人生成：%s", exc)
                    paths = self._split_per_record(
                        records, stems, target_dir, temp_dir, kwargs, template, delay,
                        temp_paths)
                    how = "逐人生成（模板内容超一页）"
                return {"dir": target_dir, "paths": paths, "how": how,
                        "count": len(paths), "total": len(records)}
            finally:
                if not keep_temp:
                    for leftover in temp_paths:
                        try:
                            if os.path.exists(leftover):
                                os.remove(leftover)
                        except Exception:
                            pass

        self._run_async(
            work,
            on_success=self._after_pdf_split,
            busy="正在通过 WPS 转换 PDF（%d 人，每位一个文件）…" % len(records),
        )

    def _split_per_record(self, records, stems, target_dir, temp_dir, kwargs,
                          template, delay, temp_paths):
        """回退方案：一条记录一份 DOCX，批量转 PDF 后按 stems 改名。"""
        docx_list = []
        for index, record in enumerate(records, 1):
            docx_path = os.path.join(temp_dir, "split_%03d.docx" % index)
            word_generator.create_certificate_doc([record], template, docx_path, **kwargs)
            docx_list.append(docx_path)
            temp_paths.append(docx_path)
        pdfs = wps_engine.convert_docx_to_pdf(docx_list, temp_dir, delay)
        temp_paths.extend(pdfs)
        os.makedirs(target_dir, exist_ok=True)
        written = []
        for stem, produced in zip(stems, pdfs):
            target = os.path.join(target_dir, stem + ".pdf")
            if os.path.exists(target):
                os.remove(target)
            shutil.move(produced, target)
            written.append(target)
        return written

    def _pdf_prefix(self):
        """拆分模式的文件名前缀：模板名去掉扩展名，取不到就用「奖状」。"""
        if self.template_path:
            name = os.path.splitext(os.path.basename(self.template_path))[0]
            name = pdf_export.safe_name(name, "奖状", limit=20)
            if name and name not in ("default_template", "default_template_纵向"):
                return name
        return "奖状"

    def _after_pdf(self, result):
        message = "已生成 %d 页 PDF：\n%s" % (result["pages"], result["path"])
        records = result.get("records", result["pages"])
        if result["pages"] > records:
            message += ("\n\n注意：名单 %d 人却出了 %d 页，说明模板一页放不下一个人"
                        "（内容超高）。请把行距/字号压小，或改用 16K 模板，"
                        "否则打印会一张有字一张空白。"
                        % (records, result["pages"]))
        messagebox.showinfo("导出完成", message, parent=self.root)
        self.status_var.set("PDF 已生成：%s（%d 页）" % (
            os.path.basename(result["path"]), result["pages"]))

    def _after_pdf_split(self, result):
        folder = result["dir"]
        count = result["count"]
        message = ("已生成 %d 个 PDF（%s，每位学生一个）：\n%s\n\n"
                   "文件名按名单顺序编号并带姓名，例如「%s」。" % (
                       count, result["how"], folder,
                       os.path.basename(result["paths"][0]) if result["paths"] else "奖状-001.pdf"))
        if result["how"].startswith("逐人"):
            message += ("\n\n提示：模板一页放不下一个人（内容超高），已改为逐人生成；"
                        "把行距/字号压小或换 16K 模板后，拆分只需一次转换、更快。")
        messagebox.showinfo("导出完成", message, parent=self.root)
        self.status_var.set("已生成 %d 个 PDF（每位学生一个）：%s" % (
            count, os.path.basename(folder.rstrip("\\/")) or folder))
        try:
            os.startfile(folder)      # 打开刚放好的一批 PDF 的文件夹
        except Exception:
            pass

    # ------------------------------------------------------------ 打印
    def print_certificates(self):
        if not self._license_allows():
            return self._warn_license_blocked()
        if not self._check_wps_ready():
            return
        if not self._check_ready():
            return

        # 先选打印机与份数：打印机取上次用过的那台，份数取配置里的默认值
        choice = printer_dialog.ask_printer(
            self.root,
            current=self.cfg.get("print", "printer", ""),
            copies=self.cfg.get_int("print", "copies", 1))
        if not choice:
            return
        printer = choice["printer"]
        copies = choice["copies"]
        # 记住这次的选择，下次开对话框默认就是它
        self.cfg.update({("print", "printer"): printer,
                         ("print", "copies"): str(copies)})

        records = self._records()
        target = "打印机「%s」" % printer if printer else "系统默认打印机"
        ok = messagebox.askyesno(
            "确认打印",
            "将把 %d 页奖状按每页 %d 份发送到%s。\n\n"
            "（临时文档隔离，打印后自动清理）\n是否继续？" % (len(records), copies, target),
            parent=self.root)
        if not ok:
            return

        kwargs = self._generator_kwargs()
        template = self.template_path
        keep_temp = self.cfg.get_bool("print", "keep_temp", False)
        delay = self.cfg.get_int("wps", "task_delay_ms", 500)

        def work():
            temp_dir = get_temp_dir()
            temp_docx = os.path.join(temp_dir, "print_%s.docx" % uuid.uuid4().hex[:8])
            word_generator.create_certificate_doc(records, template, temp_docx, **kwargs)
            try:
                wps_engine.print_docx(temp_docx, copies, delay, printer=printer or None)
                return {"pages": len(records), "copies": copies,
                        "temp": temp_docx, "printer": printer}
            finally:
                if keep_temp:
                    log.info("保留打印临时文件：%s", temp_docx)
                else:
                    try:
                        if os.path.exists(temp_docx):
                            os.remove(temp_docx)
                    except Exception:
                        pass

        self._run_async(
            work,
            on_success=lambda r: self._after_print(r),
            busy="正在发送打印任务（%d 页 × %d 份）…" % (len(records), copies),
        )

    def _after_print(self, result):
        printer = result.get("printer") or ""
        target = "打印机「%s」" % printer if printer else "系统默认打印机"
        self.status_var.set("已发送打印任务：%d 页 × %d 份 → %s" %
                            (result["pages"], result["copies"],
                             printer or "系统默认打印机"))
        messagebox.showinfo("打印已提交",
                            "已向%s提交 %d 页 × %d 份。"
                            % (target, result["pages"], result["copies"]),
                            parent=self.root)

    # ------------------------------------------------------------ WPS
    def _probe_wps_async(self):
        allow_word = self.cfg.get_bool("wps", "allow_word_fallback", False)
        enabled = self.cfg.get("wps", "enabled", "auto")

        def work():
            return wps_engine.detect_wps(
                allow_word=allow_word, enabled=enabled,
                exe_path=(self.cfg.get("wps", "exe_path", "") or "").strip() or None)

        def apply(status):
            self.wps_status = status
            self.wps_var.set(status.status_text())
            state = tk.NORMAL if status.available else tk.DISABLED
            self.btn_pdf.configure(state=state)
            self.btn_print.configure(state=state)
            log.info("WPS 状态：%s", status.status_text())
            if status.available:
                # 顺手把 WPS 实例预热好：等会儿点「预览」就不用再等它启动
                wps_engine.warm_up()

        self._run_async(work, on_success=apply, busy="正在检测 WPS…", silent=True)

    def _check_wps_ready(self):
        if self.wps_status and self.wps_status.available:
            return True
        hint = (self.wps_status.hint_text() if self.wps_status else
                "正在检测 WPS，请稍候；若长时间无响应请重启程序。")
        messagebox.showwarning("PDF / 打印不可用", hint, parent=self.root)
        return False

    # ------------------------------------------------------------ 授权
    def _load_license_async(self):
        """机器码采集（WMI/磁盘序列号）要 1~2 秒，放后台；算完刷新授权条。

        后台线程只写 self._lic_ready，不碰任何 Tk 对象（跨线程调 after 不安全），
        由主线程 poll 回来再更新界面。不走 _run_async：启动阶段不必禁用按钮。
        """
        self._lic_ready = None

        def worker():
            try:
                self._lic_ready = (license_manager.hwid_info(),
                                   license_manager.license_status())
            except Exception as exc:      # noqa: BLE001 授权信息读不出也不能影响主功能
                log.warning("授权信息读取失败：%s", exc)

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(120, self._poll_license)

    def _poll_license(self):
        payload = self._lic_ready
        if payload is None:
            self.root.after(120, self._poll_license)
            return
        self._lic_ready = None
        self._apply_license_payload(payload)

    def _apply_license_payload(self, payload):
        self.hwid, self.lic_status = payload
        self._refresh_license_ui()

    def _license_allows(self):
        return license_manager.allows_use(self.lic_status)

    def _refresh_license_ui(self):
        text, bg, fg = license_manager.license_headline(self.lic_status)
        try:
            self.lic_var.set("授权：" + text)
            self.lic_label.configure(bg=bg, fg=fg)
            self.lic_bar.configure(bg=bg)
        except Exception:
            pass
        self._refresh_about()
        for callback in list(self._license_after):
            try:
                callback()
            except Exception:
                pass

    def _warn_license_blocked(self):
        text, _bg, _fg = license_manager.license_headline(self.lic_status)
        answer = messagebox.askyesno(
            "需要激活",
            "%s\n\n导出 DOCX / PDF、打印与预览需要激活；注册码只对 %s 且只对本机机器码有效。\n\n"
            "现在就输入注册码吗？"
            % (text, license_manager.PRODUCT_ID),
            parent=self.root)
        if answer:
            self.open_license_dialog()
        return False

    def apply_license(self, lic):
        """校验并保存注册码；成功返回 (True, 文案)。"""
        hwid = self.hwid or license_manager.hwid_info()
        self.hwid = hwid
        code, claims = license_manager.verify_license(lic, int(time.time()), hwid)
        if code in ("ok", "tolerant"):
            try:
                license_manager.license_save(lic)
            except OSError as exc:
                return False, "注册码有效，但保存失败：%s" % exc
            self.lic_status = license_manager.license_status()
            self._refresh_license_ui()
            log.info("授权：激活成功（%s）", license_manager.LIC_MESSAGES.get(code, code))
            return True, license_manager.LIC_MESSAGES[code]
        detail = license_manager.LIC_MESSAGES.get(code, "注册码无效")
        if code == "hwid":
            detail = "%s（本机机器码 %s）" % (
                detail, license_manager.group_hwid(hwid.get("hwid", "")))
        log.info("授权：激活失败（%s）", code)
        return False, detail

    def open_license_dialog(self):
        if getattr(self, "_lic_dialog", None) is not None and self._lic_dialog.winfo_exists():
            self._lic_dialog.lift()
            self._lic_dialog.focus_set()
            return
        self._lic_dialog = LicenseDialog(self.root, self)

    def _license_refresh_clicked(self):
        hwid = license_manager.hwid_info(force=True)
        self.hwid = hwid
        self.lic_status = license_manager.license_status()
        self._refresh_license_ui()
        self.status_var.set("本机机器码：%s" % license_manager.group_hwid(hwid.get("hwid", "")))

    # ------------------------------------------------------------ 异步
    def _run_async(self, func, on_success=None, on_error=None, busy=None, silent=False):
        if busy and not silent:
            self.status_var.set(busy)
        self.root.configure(cursor="watch")
        self._set_buttons_enabled(False)

        def worker():
            try:
                result = func()
            except Exception as exc:
                log.exception("后台任务异常")
                self.root.after(0, lambda e=exc: self._finish_error(e, on_error, silent))
            else:
                self.root.after(0, lambda r=result: self._finish_ok(r, on_success))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_ok(self, result, on_success):
        self.root.configure(cursor="")
        self._set_buttons_enabled(True)
        if on_success:
            try:
                on_success(result)
            except Exception as exc:
                log.exception("回调异常")
                messagebox.showerror("处理失败", str(exc), parent=self.root)

    def _finish_error(self, exc, on_error, silent=False):
        self.root.configure(cursor="")
        self._set_buttons_enabled(True)
        text = str(exc) or exc.__class__.__name__
        self.status_var.set("操作失败：%s" % text.splitlines()[0])
        if on_error:
            on_error(exc)
            return
        if not silent:
            messagebox.showerror("操作失败", text, parent=self.root)

    def _set_buttons_enabled(self, enabled):
        state = tk.NORMAL if enabled else tk.DISABLED
        for btn in (self.btn_import, self.btn_docx, self.btn_sample, self.btn_clear):
            btn.configure(state=state)
        if enabled:
            wps_state = tk.NORMAL if (self.wps_status and self.wps_status.available) \
                else tk.DISABLED
        else:
            wps_state = tk.DISABLED
        self.btn_pdf.configure(state=wps_state)
        self.btn_print.configure(state=wps_state)

    # ------------------------------------------------------------ 关闭
    def _on_close(self):
        try:
            width = self.root.winfo_width()
            height = self.root.winfo_height()
            if width > 300 and height > 300:
                self.cfg.set("ui", "window_width", width)
                self.cfg.set("ui", "window_height", height)
        except Exception:
            pass
        try:
            # 收掉预览用的常驻 WPS 实例，别把 wps.exe 留在后台
            wps_engine.shutdown_worker()
        except Exception:
            pass
        self.root.destroy()
