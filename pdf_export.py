# -*- coding: utf-8 -*-
"""导出 PDF 的两种落盘方式：合并成一个文件 / 每位学生一个文件（按页拆分）。

合并用一个 PDF（一页一位，适合整批打印、存档）；
拆分把同一份 PDF 按页拆成多个单页 PDF，文件名带序号与姓名（适合逐个发给孩子）。

拆页用 pymupdf（预览窗口渲染也用它），不额外调 WPS，几十个人只需一次转换。
若模板内容超出一页导致「PDF 页数 ≠ 人数」，split_pdf() 抛 PageCountMismatch，
由调用方回退成「每人单独生成再批量转换」，绝不会把某人的奖状切到别人文件里。
"""

import logging
import os
import re

log = logging.getLogger(__name__)

MODE_MERGE = "merge"
MODE_SPLIT = "split"
MODE_LABELS = {
    MODE_MERGE: "合并成一个 PDF（每页一位）",
    MODE_SPLIT: "每位学生一个 PDF（文件名带姓名）",
}
MODES = (MODE_MERGE, MODE_SPLIT)

_ILLEGAL_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]')
_MAX_NAME_LEN = 40


class PageCountMismatch(Exception):
    """PDF 页数与人数对不上，不能按页拆分。"""


def normalize_mode(value, default=MODE_MERGE):
    """把配置里的字符串收敛成 merge / split。"""
    value = (value or "").strip().lower()
    return value if value in MODES else default


def _import_pymupdf():
    try:
        import pymupdf
        return pymupdf
    except Exception:                     # noqa: BLE001 老版本叫 fitz
        try:
            import fitz as pymupdf
            return pymupdf
        except Exception:                 # noqa: BLE001
            return None


def safe_name(text, fallback="", limit=_MAX_NAME_LEN):
    """去掉 Windows 文件名里的非法字符与首尾空白/点。"""
    value = _ILLEGAL_CHARS.sub("", str(text or "")).strip().strip(".")
    value = re.sub(r"\s+", " ", value)
    if len(value) > limit:
        value = value[:limit].rstrip()
    return value or fallback


def student_stems(records, prefix="奖状", width=3):
    """按名单顺序生成每人的文件名（不含扩展名）。

    例：奖状-001-张三、奖状-002-李四；姓名为空时用 奖状-001。
    序号补齐到 width 位，资源管理器里按名称排序正好是名单顺序。
    """
    prefix = safe_name(prefix, "奖状", limit=20)
    total = len(records)
    if total >= 1000:
        width = max(width, len(str(total)))
    stems = []
    for index, record in enumerate(records, 1):
        name = ""
        if isinstance(record, dict):
            name = safe_name(record.get("name"), "", limit=20)
        tail = "-%0*d" % (width, index)
        stems.append("%s%s%s" % (prefix, tail, ("-" + name) if name else ""))
    return stems


def pdf_page_count(pdf_path):
    pymupdf = _import_pymupdf()
    if pymupdf is None:
        raise RuntimeError("缺少 PDF 渲染组件（pymupdf），无法拆分 PDF")
    doc = pymupdf.open(pdf_path)
    try:
        return doc.page_count
    finally:
        doc.close()


def split_pdf(pdf_path, output_dir, stems):
    """把 pdf_path 按页拆成 len(stems) 个单页 PDF，写到 output_dir。

    返回实际写出的路径列表；页数与 stems 数量不一致时抛 PageCountMismatch。
    """
    pymupdf = _import_pymupdf()
    if pymupdf is None:
        raise RuntimeError("缺少 PDF 渲染组件（pymupdf），无法拆分 PDF")
    if not os.path.isfile(pdf_path):
        raise RuntimeError("待拆分的 PDF 不存在：%s" % pdf_path)
    if not stems:
        raise RuntimeError("没有可拆分的名单")

    os.makedirs(output_dir, exist_ok=True)
    source = pymupdf.open(pdf_path)
    written = []
    try:
        pages = source.page_count
        if pages != len(stems):
            raise PageCountMismatch(
                "PDF 共 %d 页，名单 %d 人，无法按页一一对应" % (pages, len(stems)))
        for index, stem in enumerate(stems):
            target = os.path.join(output_dir, stem + ".pdf")
            single = pymupdf.open()
            try:
                single.insert_pdf(source, from_page=index, to_page=index)
                single.save(target, garbage=3, deflate=True)
            finally:
                single.close()
            written.append(target)
    finally:
        source.close()
    log.info("PDF 已按页拆分：%s → %d 个文件（%s）", pdf_path, len(written), output_dir)
    return written


def merge_pdfs(pdf_paths, output_path):
    """把多个 PDF 依次拼成一个（拆分模式回退失败时的兜底用不到，留着备用）。"""
    pymupdf = _import_pymupdf()
    if pymupdf is None:
        raise RuntimeError("缺少 PDF 渲染组件（pymupdf）")
    merged = pymupdf.open()
    try:
        for path in pdf_paths:
            if not os.path.isfile(path):
                continue
            part = pymupdf.open(path)
            try:
                merged.insert_pdf(part)
            finally:
                part.close()
        merged.save(output_path, garbage=3, deflate=True)
    finally:
        merged.close()
    return output_path
