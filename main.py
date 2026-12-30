# -*- coding: utf-8 -*-
"""证书/奖状速打 · 程序入口。

流程：初始化配置 → 安装全局异常钩子 → 启动界面（界面内部异步探测 WPS）。

命令行：
    python main.py              启动界面
    python main.py --selftest   自检（配置、模板、占位符、DOCX 生成），结果写入 %TEMP%/cert_app_selftest.txt
    python main.py --selftest --full   追加 WPS→PDF 实测
    python main.py --version    查看版本
"""

import argparse
import datetime
import logging
import logging.handlers
import os
import sys
import traceback

import path_util
from config_manager import ConfigManager
from path_util import find_sample_list, get_app_dir, get_log_path, get_temp_dir

from app_version import APP_TITLE, APP_VERSION  # 名称与版本号唯一来源

log = logging.getLogger(__name__)


def setup_logging():
    """日志写 %TEMP%/cert_app.log；失败时静默降级为仅控制台。"""
    root_logger = logging.getLogger()
    root_logger.setLevel(logging.INFO)
    formatter = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s: %(message)s")

    try:
        handler = logging.handlers.RotatingFileHandler(
            get_log_path(), maxBytes=1024 * 1024, backupCount=2, encoding="utf-8")
        handler.setFormatter(formatter)
        root_logger.addHandler(handler)
    except Exception:
        pass

    if sys.stderr is not None:
        console = logging.StreamHandler(sys.stderr)
        console.setFormatter(formatter)
        root_logger.addHandler(console)


def install_exception_hook():
    """无控制台环境下异常不可见，统一 messagebox + 写日志。"""
    def hook(exc_type, exc_value, exc_tb):
        if issubclass(exc_type, KeyboardInterrupt):
            sys.__excepthook__(exc_type, exc_value, exc_tb)
            return
        detail = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        log.critical("未捕获异常：\n%s", detail)
        try:
            from tkinter import messagebox
            messagebox.showerror(
                "程序出错",
                "发生未处理的错误：\n\n%s\n\n详细信息已写入日志：\n%s"
                % (exc_value, get_log_path()))
        except Exception:
            pass

    sys.excepthook = hook


def enable_dpi_awareness():
    if os.name != "nt":
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            import ctypes
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


# ---------------------------------------------------------------- 自检

def _out(text=""):
    if sys.stdout is not None:
        try:
            print(text)
        except Exception:
            pass


def run_selftest(full=False):
    """无界面自检，返回退出码。结果同时写文件，便于窗口版 EXE 验证。"""
    import excel_parser
    import template_manager
    import word_generator
    import wps_engine

    report = []
    failures = []
    skips = []

    class SkipCheck(Exception):
        """环境不具备（如本机没有可用的 WPS）时跳过，不算失败。"""

    def check(name, func):
        try:
            detail = func() or ""
            report.append("[PASS] %s%s" % (name, ("：" + str(detail)) if detail else ""))
        except SkipCheck as exc:
            report.append("[SKIP] %s：%s" % (name, exc))
            skips.append(name)
        except Exception as exc:
            report.append("[FAIL] %s：%s" % (name, exc))
            failures.append(name)
            log.exception("自检项失败：%s", name)

    report.append("%s 自检 %s（%s）" % (APP_TITLE, APP_VERSION,
                                       datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    report.append("Python：%s" % sys.version.split()[0])
    report.append("程序目录：%s" % path_util.get_app_dir())
    report.append("")

    config = ConfigManager().load()
    state = {}

    def step_config():
        if config.readonly:
            return "只读降级：%s" % config.readonly_reason
        if not os.path.isfile(config.path):
            raise RuntimeError("未生成 config.ini：%s" % config.path)
        return config.path

    check("配置初始化", step_config)

    def step_sections():
        missing = [s for s in ("paths", "template", "page", "seal", "export",
                               "print", "wps", "ui", "placeholder")
                   if not config.cp.has_section(s)]
        if missing:
            raise RuntimeError("缺少配置节：%s" % missing)
        return "9 个配置节齐全"

    check("配置节完整性", step_sections)

    def step_missing_fill():
        config.cp.remove_option("ui", "window_width")
        config.load()
        if not config.cp.has_option("ui", "window_width"):
            raise RuntimeError("缺失项未自动补全")
        return "删除 ui.window_width 后重启已补回默认值"

    check("缺失项补全", step_missing_fill)

    def step_template():
        template_dir = config.template_dir()
        path = template_manager.ensure_default_template(template_dir)
        if not path or not os.path.isfile(path):
            raise RuntimeError("默认模板落地失败")
        state["template"] = path
        names = [n for n, _ in template_manager.BUNDLED_TEMPLATES
                 if os.path.isfile(os.path.join(template_dir, n))]
        state["portrait_template"] = os.path.join(
            template_dir, template_manager.PORTRAIT_TEMPLATE_NAME)
        return "%s（模板目录已有 %d 个内置模板）" % (path, len(names))

    check("默认模板", step_template)

    def step_scan():
        tokens = template_manager.scan_placeholders(state["template"])
        required = {"姓名", "奖项", "颁发单位", "日期"}
        missing = required - set(tokens)
        if missing:
            raise RuntimeError("缺少占位符：%s" % missing)
        state["tokens"] = tokens
        return "、".join(tokens)

    check("占位符扫描", step_scan)

    def step_page():
        # 按模板自身方向校验是否属于 16K（大 16K / 正 16K 都算合格），
        # 用户把默认规格改成正 16K 时不应误报失败。
        path = state["template"]
        orientation = template_manager.template_orientation(path)
        for spec in ("big_16k", "std_16k"):
            matched, actual, target = template_manager.check_page_spec(
                path, spec, orientation=orientation)
            if matched:
                state["orientation"] = orientation
                return "%s %s×%smm（%s）" % (
                    template_manager.orientation_label(orientation),
                    actual[0], actual[1],
                    "大 16K" if spec == "big_16k" else "正 16K")
        _matched, actual, target = template_manager.check_page_spec(
            path, config.get("page", "spec", "std_16k"), orientation=orientation)
        raise RuntimeError("模板 %s×%smm 不是 16K（目标 %s×%smm）" % (
            actual[0], actual[1], target[0], target[1]))

    check("页面方向与 16K", step_page)

    def step_portrait_template():
        path = state.get("portrait_template")
        if not path or not os.path.isfile(path):
            raise RuntimeError("纵向内置模板缺失：%s" % path)
        matched, actual, target = False, (0.0, 0.0), (0.0, 0.0)
        for spec in ("std_16k", "big_16k"):
            matched, actual, target = template_manager.check_page_spec(
                path, spec, orientation="portrait")
            if matched:
                break
        if not matched:
            raise RuntimeError("纵向模板页面 %s×%smm，应为 %s×%smm" % (
                actual[0], actual[1], target[0], target[1]))
        tokens = template_manager.scan_placeholders(path)
        missing = {"姓名", "奖项", "颁发单位", "日期"} - set(tokens)
        if missing:
            raise RuntimeError("纵向模板缺占位符：%s" % missing)
        state["portrait_ready"] = path
        return "%s %s×%smm，占位符 %s" % (
            os.path.basename(path), actual[0], actual[1], "、".join(tokens))

    check("纵向默认模板", step_portrait_template)

    def step_generate():
        records = [
            {"name": "张小明", "award": "三好学生", "issuer": "星辰实验学校",
             "year": "2026", "month": "12", "day": "29"},
            {"name": "李思远", "award": "优秀学生干部", "issuer": "星辰实验学校",
             "year": "2026", "month": "12", "day": "29"},
            {"name": "王雨欣", "award": "学习进步之星", "issuer": "星辰实验学校",
             "year": "2026", "month": "12", "day": "29"},
        ]
        state["records"] = records
        out = os.path.join(get_temp_dir(), "selftest_ok.docx")
        result = word_generator.create_certificate_doc(
            records, state["template"], out, with_background=False,
            page_spec="big_16k", orientation=state.get("orientation", "landscape"))
        state["docx"] = out
        if result.pages != 3:
            raise RuntimeError("页数异常：%s" % result.pages)
        if not os.path.isfile(out) or os.path.getsize(out) < 1000:
            raise RuntimeError("输出文件异常")
        return "%s，%d 页，%s %s×%smm" % (
            out, result.pages, template_manager.orientation_label(result.orientation),
            result.page_mm[0], result.page_mm[1])

    check("生成 DOCX（无背景）", step_generate)

    def step_seal():
        """印章：选「带印章」插进 DOCX，选「无印章」文档里不多一张图。"""
        from docx import Document
        from PIL import Image, ImageDraw

        seal_png = os.path.join(get_temp_dir(), "selftest_seal.png")
        canvas = Image.new("RGBA", (400, 400), (0, 0, 0, 0))
        draw = ImageDraw.Draw(canvas)
        draw.ellipse((12, 12, 388, 388), outline=(200, 20, 20, 255), width=16)
        canvas.save(seal_png)

        common = dict(with_background=False, page_spec="big_16k",
                      orientation=state.get("orientation", "landscape"))
        on_path = os.path.join(get_temp_dir(), "selftest_seal_on.docx")
        on_result = word_generator.create_certificate_doc(
            state["records"][:1], state["template"], on_path,
            with_seal=True, seal_image=seal_png,
            seal_pos=(0.80, 0.76), seal_size_mm=40, **common)
        if not on_result.has_seal:
            raise RuntimeError("印章未插入：%s" % on_result.warning_text())
        on_parts = [str(p.partname) for p in Document(on_path).part.package.iter_parts()]
        if not any("cert_seal" in name for name in on_parts):
            raise RuntimeError("DOCX 里找不到印章图片部件")

        off_path = os.path.join(get_temp_dir(), "selftest_seal_off.docx")
        off_result = word_generator.create_certificate_doc(
            state["records"][:1], state["template"], off_path,
            with_seal=False, **common)
        off_parts = [str(p.partname) for p in Document(off_path).part.package.iter_parts()]
        if any("cert_seal" in name for name in off_parts):
            raise RuntimeError("选了「无印章」却插入了印章图")
        if off_result.has_seal:
            raise RuntimeError("无印章时 has_seal 应为 False")
        return "带印章 40mm 已插入，无印章时不含印章图"

    check("印章插入与无印章", step_seal)

    def step_pdf_split():
        """每位学生一个 PDF：把一份 3 页 PDF 按页拆成 3 个单页文件，文件名带序号姓名。"""
        import pdf_export
        pymupdf = pdf_export._import_pymupdf()
        if pymupdf is None:
            raise SkipCheck("缺少 pymupdf，无法验证 PDF 拆分")

        temp_dir = get_temp_dir()
        source = os.path.join(temp_dir, "selftest_split_src.pdf")
        doc = pymupdf.open()
        for _ in range(3):
            doc.new_page(width=595, height=842)
        doc.save(source)
        doc.close()

        out_dir = os.path.join(temp_dir, "selftest_split")
        records = (state["records"] or [])[:3] or [{"name": "张三"}, {"name": "李四"},
                                                   {"name": "王五"}]
        records = list(records) + [{"name": "占位%d" % i} for i in range(3 - len(records))]
        stems = pdf_export.student_stems(records, prefix="奖状")
        paths = pdf_export.split_pdf(source, out_dir, stems)
        if len(paths) != 3:
            raise RuntimeError("拆分数量不对：%d" % len(paths))
        for path in paths:
            if pdf_export.pdf_page_count(path) != 1:
                raise RuntimeError("拆分后的文件不是单页：%s" % path)
        if pdf_export.normalize_mode("") != "merge" or \
                pdf_export.normalize_mode("SPLIT") != "split":
            raise RuntimeError("导出方式取值归一化异常")
        return "3 页 PDF 拆成 3 个单页文件，命名如 %s" % os.path.basename(paths[0])

    check("PDF 拆分（每位学生一个）", step_pdf_split)

    def step_orientation_switch():
        """横向模板切纵向输出：页面尺寸应变为 195×270mm，页数不变。"""
        from docx import Document
        out = os.path.join(get_temp_dir(), "selftest_portrait.docx")
        result = word_generator.create_certificate_doc(
            state["records"], state["template"], out, with_background=False,
            page_spec="big_16k", orientation="portrait")
        section = Document(out).sections[0]
        width, height = section.page_width.mm, section.page_height.mm
        if abs(width - 195.0) > 1 or abs(height - 270.0) > 1:
            raise RuntimeError("纵向尺寸未生效：%s×%smm" % (width, height))
        if result.pages != len(state["records"]):
            raise RuntimeError("纵向页数异常：%s" % result.pages)
        return "纵向 %s×%smm，%d 页（与横向互不串页）" % (
            round(width, 1), round(height, 1), result.pages)

    check("方向切换（横向→纵向）", step_orientation_switch)

    def step_verify_docx():
        from docx import Document
        doc = Document(state["docx"])
        text = "\n".join(p.text for p in doc.paragraphs)
        for name in ("张小明", "李思远", "王雨欣"):
            if name not in text:
                raise RuntimeError("未写入姓名：%s" % name)
        if "{{" in text:
            raise RuntimeError("仍有未替换占位符")
        if "三好学生" not in text:
            raise RuntimeError("未写入奖项")
        return "姓名/奖项/单位均已替换，无残留占位符"

    check("占位符替换结果校验", step_verify_docx)

    def step_multi_run():
        """模拟占位符被拆成多个 run 的情况。"""
        from docx import Document
        path = os.path.join(get_temp_dir(), "selftest_multirun.docx")
        doc = Document()
        p = doc.add_paragraph()
        p.add_run("{{姓").bold = True
        p.add_run("名}}")
        doc.add_paragraph("荣获“{{奖项}}”。")
        doc.save(path)

        from placeholder_replacer import build_resolver, replace_placeholders
        doc = Document(path)
        record = {"name": "赵一诺", "award": "阅读之星",
                  "issuer": "星辰实验学校", "year": "2026", "month": "12", "day": "29"}
        replace_placeholders(doc, build_resolver(record))
        text = "\n".join(p.text for p in doc.paragraphs)
        if "赵一诺" not in text or "{{" in text:
            raise RuntimeError("跨 run 替换失败：%s" % text)
        return "跨 run 占位符替换成功"

    check("跨 run 占位符", step_multi_run)

    def step_excel():
        from openpyxl import Workbook
        path = os.path.join(get_temp_dir(), "selftest_list.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.append(["姓名", "奖项", "颁发单位"])
        ws.append(["陈子涵", "文明礼仪标兵", "星辰实验学校"])
        ws.append([None, None, None])
        ws.append(["合计", "1", ""])
        wb.save(path)
        result = excel_parser.parse_excel(path)
        if result.record_count != 1:
            raise RuntimeError("有效行数异常：%s" % result.record_count)
        if result.detected.get("name") != "姓名":
            raise RuntimeError("表头识别失败")
        return "识别 %s，跳过 %d 行" % (result.detected, result.skipped_rows)

    check("Excel 解析与表头识别", step_excel)

    def step_sample():
        """「加载示例」依赖 程序目录\\示例\\示例名单.xlsx，打包时最容易漏。"""
        path = find_sample_list()
        if not os.path.isfile(path):
            raise RuntimeError("缺少示例名单：%s" % path)
        result = excel_parser.parse_excel(path)
        if result.record_count < 1:
            raise RuntimeError("示例名单没有可用数据")
        if "name" not in result.detected or "award" not in result.detected:
            raise RuntimeError("示例名单表头无法识别：%s" % result.headers)
        return "%s（%d 条，表头 %s）" % (path, result.record_count,
                                     "、".join(result.headers))

    check("示例名单（加载示例）", step_sample)

    def step_wps():
        status = wps_engine.detect_wps(
            allow_word=config.get_bool("wps", "allow_word_fallback", False),
            enabled=config.get("wps", "enabled", "auto"))
        state["wps"] = status
        if status.available:
            return "%s（%s）" % (status.engine, status.prog_id)
        return "未检测到（PDF/打印不可用，DOCX 不受影响）：%s" % status.error

    check("WPS 引擎探测", step_wps)

    def step_printers():
        # 验证 win32print 真的能枚举打印机（打包漏了 hiddenimports 时这里会失败）
        import printers
        names, default = printers.list_printers()
        if not names:
            raise SkipCheck("本机没有安装打印机")
        state["printers"] = names
        return "%d 台，系统默认：%s" % (len(names), default or "未设置")

    check("打印机枚举", step_printers)

    if full:
        def step_pdf():
            if not state.get("wps") or not state["wps"].available:
                raise SkipCheck("本机没有可用于自动化的 WPS，PDF 实测跳过")
            pdfs = wps_engine.convert_docx_to_pdf(state["docx"])
            pdf = pdfs[0]
            if not os.path.isfile(pdf) or os.path.getsize(pdf) < 1000:
                raise RuntimeError("PDF 生成异常")
            state["pdf"] = pdf
            return "%s（%d 字节）" % (pdf, os.path.getsize(pdf))

        check("WPS→PDF 实测", step_pdf)

        def step_pdf_pages():
            import re
            if not state.get("pdf"):
                raise SkipCheck("无 PDF 可校验（WPS 不可用）")
            with open(state["pdf"], "rb") as f:
                data = f.read()
            pages = len(re.findall(rb"/Type\s*/Page[^s]", data))
            if pages < 3:
                raise RuntimeError("PDF 页数不足：%d" % pages)
            return "PDF 页数 %d" % pages

        check("PDF 页数", step_pdf_pages)

        def step_preview():
            """预览依赖的 PDF→PNG 渲染是否可用（打包后最容易漏的就是这个）。"""
            from preview_window import _page_sizes, _render_page_png
            if not state.get("pdf"):
                raise SkipCheck("无 PDF 可渲染（WPS 不可用）")
            sizes = _page_sizes(state["pdf"])
            if not sizes:
                raise RuntimeError("取不到 PDF 页面尺寸")
            png, (width, height) = _render_page_png(state["pdf"], 0, 96.0 / 72.0)
            if len(png) < 1000 or width < 100 or height < 100:
                raise RuntimeError("渲染结果异常：%d 字节 %d×%d" % (len(png), width, height))
            return "第 1 页 %d×%d px（PNG %d 字节），共 %d 页" % (
                width, height, len(png), len(sizes))

        check("预览渲染（PDF→PNG）", step_preview)

    report.append("")
    if failures:
        summary = "失败 %d 项：%s" % (len(failures), "、".join(failures))
    elif skips:
        summary = "通过（%d 项跳过：本机 WPS 不可用，装好完整版 WPS 后再跑一次 --selftest --full 即可）" % len(skips)
    else:
        summary = "全部通过"
    report.append("结果：%s" % summary)
    text = "\n".join(report)
    _out(text)

    try:
        with open(os.path.join(os.path.dirname(get_log_path()),
                               "cert_app_selftest.txt"), "w", encoding="utf-8") as f:
            f.write(text + "\n")
    except Exception:
        pass
    return 0 if not failures else 1


# ---------------------------------------------------------------- 入口

def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    parser = argparse.ArgumentParser(description=APP_TITLE)
    parser.add_argument("--version", action="store_true", help="显示版本")
    parser.add_argument("--selftest", action="store_true", help="无界面自检")
    parser.add_argument("--full", action="store_true", help="自检包含 PDF 实测")
    args = parser.parse_args(argv)

    if args.version:
        _out("%s %s" % (APP_TITLE, APP_VERSION))
        return 0

    setup_logging()
    log.info("启动：版本 %s，frozen=%s", APP_VERSION, getattr(sys, "frozen", False))

    if args.selftest:
        return run_selftest(full=args.full)

    config = ConfigManager().load()
    if config.readonly:
        log.warning("配置降级：%s", config.readonly_reason)

    install_exception_hook()
    enable_dpi_awareness()

    import tkinter as tk
    from ui import CertificateApp

    root = tk.Tk()
    try:
        icon = path_util.resource_path("app.ico")
        if os.path.isfile(icon):
            root.iconbitmap(icon)
    except Exception as exc:
        log.info("图标加载失败：%s", exc)

    app = CertificateApp(root, config)   # noqa: F841
    root.mainloop()
    log.info("程序退出")
    return 0


if __name__ == "__main__":
    sys.exit(main())
