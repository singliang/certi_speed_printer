# -*- coding: utf-8 -*-
"""模板管理：内置默认模板落地、模板列表、占位符扫描、页面尺寸检查。"""

import logging
import os
import shutil

from docx import Document

from path_util import ensure_dir, get_legacy_template_dir, get_user_template_dir, resource_path, unique_path
from placeholder_replacer import collect_tokens, template_has_background

log = logging.getLogger(__name__)

DEFAULT_TEMPLATE_NAME = "default_template.docx"
PORTRAIT_TEMPLATE_NAME = "default_template_纵向.docx"
# 随包模板：首次运行按需铺到模板目录（只补缺失，不覆盖用户改过的）
BUNDLED_TEMPLATES = (
    (DEFAULT_TEMPLATE_NAME, "landscape"),
    (PORTRAIT_TEMPLATE_NAME, "portrait"),
)

# 16K 规格（mm，纵向为基准）
PAGE_SPECS = {
    "big_16k": (195.0, 270.0),
    "std_16k": (185.0, 260.0),
}
PAGE_SPEC_LABELS = {
    "big_16k": "大 16K (195×270mm)",
    "std_16k": "正 16K (185×260mm)",
}

ORIENTATIONS = ("landscape", "portrait")
ORIENTATION_LABELS = {"landscape": "横向", "portrait": "纵向"}

# 背景图 / 印章图认的扩展名（下拉里能直接选的、浏览时能导入的同一套）
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff")


def target_size(spec="std_16k", orientation="landscape"):
    """返回目标页面宽高（mm）：横向时把 16K 的宽高对调。"""
    width, height = PAGE_SPECS.get(spec, PAGE_SPECS["std_16k"])
    if orientation == "landscape":
        return (height, width)
    return (width, height)


def orientation_label(orientation):
    return ORIENTATION_LABELS.get(orientation, orientation)


def bundled_template_path(name=DEFAULT_TEMPLATE_NAME):
    """随包的内置模板路径。

    打包后位于 _MEIPASS；开发态取程序目录，程序目录没有时退回 templates 目录
    （模板的唯一来源是程序目录下的 templates）。
    """
    path = resource_path(name)
    if os.path.isfile(path):
        return path
    alt = os.path.join(get_user_template_dir(), name)
    return alt if os.path.isfile(alt) else path


def migrate_legacy_templates(template_dir):
    """把旧版 %APPDATA% 模板目录里的 docx 迁进新目录（只补缺失，不覆盖）。

    返回迁移的文件名列表；无旧目录时返回空列表。
    """
    legacy = get_legacy_template_dir()
    if os.path.abspath(legacy) == os.path.abspath(template_dir) or not os.path.isdir(legacy):
        return []
    moved = []
    try:
        names = [n for n in os.listdir(legacy)
                 if n.lower().endswith(".docx") and not n.startswith("~$")]
    except Exception:
        return []
    for name in names:
        target = os.path.join(template_dir, name)
        if os.path.isfile(target):
            continue
        try:
            shutil.copy2(os.path.join(legacy, name), target)
            moved.append(name)
            log.info("已迁移旧模板：%s", name)
        except Exception as exc:
            log.warning("迁移旧模板失败 %s：%s", name, exc)
    return moved


def ensure_default_template(template_dir):
    """把内置模板（横向 + 纵向）复制到模板目录。

    先迁移旧版 %APPDATA% 目录里的模板（保留用户改过的版本），再补缺失的内置模板；
    只补缺失，绝不覆盖已有文件。返回默认（横向）模板路径或 None。
    """
    ensure_dir(template_dir)
    migrate_legacy_templates(template_dir)
    first = None
    for name, _orientation in BUNDLED_TEMPLATES:
        target = os.path.join(template_dir, name)
        if name == DEFAULT_TEMPLATE_NAME:
            first = target
        if os.path.isfile(target):
            continue
        source = bundled_template_path(name)
        if not os.path.isfile(source):
            log.warning("内置模板缺失：%s", source)
            if name == DEFAULT_TEMPLATE_NAME:
                first = None
            continue
        try:
            shutil.copyfile(source, target)
            log.info("已落地默认模板：%s", target)
        except Exception as exc:
            log.warning("默认模板复制失败：%s", exc)
            if name == DEFAULT_TEMPLATE_NAME:
                first = None
    return first if first and os.path.isfile(first) else None


def bundled_name_for(orientation):
    """按方向返回内置模板文件名（找不到返回 None）。"""
    for name, orient in BUNDLED_TEMPLATES:
        if orient == orientation:
            return name
    return None


def is_bundled_template(path):
    """该文件是否为内置模板（用于判断能否安全地自动切换）。"""
    return bool(path) and os.path.basename(path) in dict(BUNDLED_TEMPLATES)


def list_templates(template_dir):
    """模板目录内所有 docx（默认模板排首位）。"""
    ensure_dir(template_dir)
    try:
        names = [n for n in os.listdir(template_dir)
                 if n.lower().endswith(".docx") and not n.startswith("~$")]
    except Exception:
        names = []
    names.sort(key=lambda n: (n != DEFAULT_TEMPLATE_NAME, n.lower()))
    return [os.path.join(template_dir, n) for n in names]


def import_template(source_path, template_dir):
    """上传模板：复制到模板目录，重名自动加序号，返回新路径。"""
    ensure_dir(template_dir)
    name = os.path.basename(source_path)
    if not name.lower().endswith(".docx"):
        raise ValueError("仅支持 .docx 模板（可在 WPS/Word 中另存为 docx）")
    target = unique_path(os.path.join(template_dir, name))
    shutil.copyfile(source_path, target)
    log.info("导入模板：%s → %s", source_path, target)
    return target


def scan_placeholders(docx_path):
    """扫描模板占位符，返回按出现顺序去重的列表。"""
    doc = Document(docx_path)
    return collect_tokens(doc)


def page_size_mm(docx_path):
    doc = Document(docx_path)
    section = doc.sections[0]
    return (round(section.page_width.mm, 1), round(section.page_height.mm, 1))


def check_page_spec(docx_path, spec="std_16k", tolerance_mm=2.0, orientation=None):
    """检查模板页面是否匹配目标规格；返回 (是否匹配, 实际尺寸mm, 目标尺寸mm)。

    orientation 为 None 时只比较 16K 尺寸（不区分横纵）；给定方向时按该方向的目标尺寸比较。
    """
    width, height = page_size_mm(docx_path)
    if orientation:
        target = target_size(spec, orientation)
        matched = (abs(width - target[0]) <= tolerance_mm
                   and abs(height - target[1]) <= tolerance_mm)
        return matched, (width, height), target

    base = PAGE_SPECS.get(spec, PAGE_SPECS["std_16k"])
    matched = ((abs(width - base[0]) <= tolerance_mm
                and abs(height - base[1]) <= tolerance_mm)
               or (abs(width - base[1]) <= tolerance_mm
                   and abs(height - base[0]) <= tolerance_mm))
    return matched, (width, height), base


def template_orientation(docx_path):
    """模板实际方向：landscape / portrait。"""
    width, height = page_size_mm(docx_path)
    return "landscape" if width > height else "portrait"


def has_background(docx_path):
    return template_has_background(Document(docx_path))


def list_images(directory):
    """背景图 / 印章图候选列表（目录里能直接选的图）。"""
    if not directory or not os.path.isdir(directory):
        return []
    exts = IMAGE_EXTS
    try:
        return sorted(os.path.join(directory, n) for n in os.listdir(directory)
                      if n.lower().endswith(exts) and not n.startswith("~$"))
    except Exception:
        return []


def import_image(source_path, directory):
    """浏览选的图：复制进背景/印章目录，重名自动加序号，返回目录内的新路径。

    源图本来就在这个目录里就直接用原路径，不重复复制。
    """
    ensure_dir(directory)
    if not os.path.isfile(source_path):
        raise ValueError("找不到文件：%s" % source_path)
    name = os.path.basename(source_path)
    if not name.lower().endswith(IMAGE_EXTS):
        raise ValueError("仅支持图片：%s" % "、".join(IMAGE_EXTS))
    if os.path.normcase(os.path.dirname(os.path.abspath(source_path))) == \
            os.path.normcase(os.path.abspath(directory)):
        return os.path.abspath(source_path)
    target = unique_path(os.path.join(directory, name))
    shutil.copyfile(source_path, target)
    log.info("导入图片：%s → %s", source_path, target)
    return target
