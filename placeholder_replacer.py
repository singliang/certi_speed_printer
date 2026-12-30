# -*- coding: utf-8 -*-
"""占位符 run 级替换（核心）+ 背景图增删。

铁律（见提示词第 5 节、第 7 节坑 1/2）：
- 只改 run.text，禁止 paragraph.text / cell.text 整体赋值（会清空全部 run 格式）
- 占位符被 Word 拆成多 run 时，段落级拼接查找，清空所有 run 后把完整文本写回第一个 run
- 固定文案（荣获、特发此状等）保持原样与原格式
- 扫描范围：正文 + 表格递归 + 页眉页脚 + 文本框
"""

import logging
import os
import re
import struct

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.text.paragraph import Paragraph

log = logging.getLogger(__name__)

TOKEN_RE = re.compile(r"\{\{\s*([^{}]{1,40}?)\s*\}\}")

# 占位符名 → 规范字段
TOKEN_ALIASES = {
    "name": ["姓名", "名字", "获奖人", "学生", "学生姓名", "name", "student"],
    "award": ["奖项", "奖项名称", "获奖名称", "荣誉", "荣誉称号", "award", "prize", "honor"],
    "class": ["班级", "班别", "班次", "所在班级", "班级名称", "班", "class", "grade"],
    "issuer": ["颁发单位", "颁奖单位", "发证单位", "颁发机构", "单位", "学校", "issuer", "organization"],
    "date": ["日期", "颁发日期", "发证日期", "时间", "date"],
    "year": ["年", "年份", "year"],
    "month": ["月", "月份", "month"],
    "day": ["日", "天", "day"],
}

# 映射值统一成「前缀:名字」两种形态：
#   f:字段   规范字段（姓名/奖项/班级/颁发单位/年/月/日/日期，带缺省值逻辑）
#   c:表头   导入的 Excel 里某一列（列名原样），用于自定义列（辅导教师、年级…）
# 旧配置里存的是裸字段名（"name" 等），读取时按 f: 处理。
MAP_FIELD_PREFIX = "f:"
MAP_COL_PREFIX = "c:"
SPECIAL_FIELDS = ("date", "year", "month", "day")
MAP_FIELDS = ("name", "award", "class", "issuer") + SPECIAL_FIELDS

_IMAGE_TYPES = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".bmp": "image/bmp",
    ".gif": "image/gif",
    ".tif": "image/tiff",
    ".tiff": "image/tiff",
}


def _image_size(path):
    """读取 png/jpg/bmp 的像素尺寸，失败返回 None。"""
    try:
        with open(path, "rb") as f:
            head = f.read(32)
            if head[:8] == b"\x89PNG\r\n\x1a\n":
                w, h = struct.unpack(">II", head[16:24])
                return w, h
            if head[:2] == b"BM":
                f.seek(18)
                w, h = struct.unpack("<ii", f.read(8))
                return abs(w), abs(h)
            if head[:2] == b"\xff\xd8":
                f.seek(2)
                while True:
                    marker = f.read(2)
                    if len(marker) < 2 or marker[0] != 0xFF:
                        return None
                    code = marker[1]
                    if code in (0xD8, 0xD9) or 0xD0 <= code <= 0xD7:
                        continue
                    length_bytes = f.read(2)
                    if len(length_bytes) < 2:
                        return None
                    length = struct.unpack(">H", length_bytes)[0]
                    if code in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                                0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                        data = f.read(5)
                        if len(data) < 5:
                            return None
                        h, w = struct.unpack(">HH", data[1:5])
                        return w, h
                    f.seek(length - 2, os.SEEK_CUR)
    except OSError:
        return None
    return None


def _fit_cover(image_path, page_cx, page_cy):
    """背景图等比铺满页面（居中裁切），返回 (cx, cy, off_x, off_y)。"""
    size = _image_size(image_path)
    if not size or not size[0] or not size[1]:
        return page_cx, page_cy, 0, 0
    width, height = size
    scale = max(page_cx / float(width), page_cy / float(height))
    cx = int(round(width * scale))
    cy = int(round(height * scale))
    return cx, cy, (page_cx - cx) // 2, (page_cy - cy) // 2


def background_fit_note(image_path, width_mm, height_mm, tolerance=0.10):
    """背景图长宽比与页面差得多时返回提示文案，否则 None。"""
    size = _image_size(image_path)
    if not size or not size[0] or not size[1]:
        return None
    page_ratio = float(width_mm) / float(height_mm)
    image_ratio = float(size[0]) / float(size[1])
    if abs(image_ratio - page_ratio) / page_ratio > tolerance:
        return ("背景图比例（%.2f:1）与页面（%.2f:1，%s×%smm）不一致，"
                "已按铺满方式居中裁切，建议换用同方向的背景图"
                % (image_ratio, page_ratio, width_mm, height_mm))
    return None


# ---------------------------------------------------------------- 遍历

def _iter_tables_paragraphs(tables, emit):
    for table in tables:
        try:
            rows = table.rows
        except Exception:
            continue
        for row in rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if emit(p):
                        yield p
                yield from _iter_tables_paragraphs(cell.tables, emit)


def _hf_parts(doc):
    parts = []
    for section in doc.sections:
        for name in ("header", "footer", "first_page_header", "first_page_footer",
                     "even_page_header", "even_page_footer"):
            try:
                parts.append(getattr(section, name))
            except Exception:
                continue
    return parts


def iter_all_paragraphs(doc):
    """正文段落 + 表格（递归）+ 页眉页脚 + 文本框，按元素去重。"""
    seen = set()

    def emit(paragraph):
        key = id(paragraph._p)
        if key in seen:
            return False
        seen.add(key)
        return True

    for p in doc.paragraphs:
        if emit(p):
            yield p

    yield from _iter_tables_paragraphs(doc.tables, emit)

    for hf in _hf_parts(doc):
        try:
            for p in hf.paragraphs:
                if emit(p):
                    yield p
            yield from _iter_tables_paragraphs(hf.tables, emit)
            for p_el in hf._element.xpath(".//w:txbxContent//w:p"):
                p = Paragraph(p_el, None)
                if emit(p):
                    yield p
        except Exception:
            continue

    # 文本框（正文/表格内的 w:txbxContent）
    for p_el in doc.element.xpath(".//w:txbxContent//w:p"):
        p = Paragraph(p_el, None)
        if emit(p):
            yield p


def collect_tokens(doc):
    """按出现顺序收集占位符名称（去重）。"""
    tokens = []
    for paragraph in iter_all_paragraphs(doc):
        for m in TOKEN_RE.finditer(paragraph.text or ""):
            token = m.group(1).strip()
            if token and token not in tokens:
                tokens.append(token)
    return tokens


# ---------------------------------------------------------------- 解析

def normalize_mapping(value):
    """把映射值统一成 f:/c: 前缀形态（空值返回空串，旧配置的裸字段名补 f:）。"""
    text = str(value or "").strip()
    if not text:
        return ""
    if text.startswith((MAP_FIELD_PREFIX, MAP_COL_PREFIX)):
        return text
    return MAP_FIELD_PREFIX + text


def mapping_target(value):
    """映射值 → (kind, name)：("field", 字段) / ("col", 表头) / (None, None)。"""
    text = normalize_mapping(value)
    if not text:
        return None, None
    kind, _sep, name = text.partition(":")
    kind = (kind or "").strip().lower()
    name = (name or "").strip()
    if not name:
        return None, None
    if kind == "c":
        return "col", name
    if kind == "f":
        return "field", name
    return None, None


def alias_field(text):
    """按占位符/列名猜规范字段（只看名字，不看映射表）。"""
    norm = str(text or "").strip().lower()
    if not norm:
        return None
    for field, aliases in TOKEN_ALIASES.items():
        if norm in aliases:
            return field
    for field, aliases in TOKEN_ALIASES.items():
        if any(alias and alias in norm for alias in aliases if len(alias) > 1):
            return field
    return None


def token_to_field(token, placeholder_map=None):
    """占位符 → 规范字段；无法识别返回 None。

    映射成「Excel 某一列」时按列名反查规范字段，查不出来返回 None
    （这种列照样能取值，只是不算内置字段）。
    """
    if placeholder_map and token in placeholder_map:
        kind, name = mapping_target(placeholder_map[token])
        if kind == "field":
            return name
        if kind == "col":
            return alias_field(name)
        return None
    return alias_field(token)


def build_resolver(record, placeholder_map=None, warnings=None):
    """构造 token → 文本 的解析函数；record 为规范字段字典（含 _cols 原文列）。

    取值顺序：占位符在映射表里的设定 → 占位符名字的语义推测。
    返回值约定（占位符绝不会以 {{ }} 的形式留在成品里）：
    - 未映射的占位符：返回占位符本身的名字，等效于「去掉花括号、保留文字」；
    - 已映射但取不到值（空单元格 / 日期全空）：返回空字符串。
    """
    def resolver(token):
        kind, name = (None, None)
        if placeholder_map and token in placeholder_map:
            kind, name = mapping_target(placeholder_map[token])
        if kind is None:                   # 没设过映射：按名字猜
            field = alias_field(token)
            if field:
                kind, name = "field", field
        if kind is None:
            if warnings is not None and "占位符未映射" not in warnings:
                warnings.append("占位符未映射")
            log.warning("占位符 {{%s}} 未映射，仅保留文字", token)
            return token
        if kind == "col":
            cols = record.get("_cols") or {}
            value = cols.get(name)
            return "" if value is None else str(value)
        if name == "date":
            year = record.get("year") or ""
            month = record.get("month") or ""
            day = record.get("day") or ""
            if not (year or month or day):
                if warnings is not None:
                    warnings.append("日期为空")
                return ""
            return "%s年%s月%s日" % (year, month, day)
        value = record.get(name)
        if value is None:
            return ""
        return str(value)

    return resolver


# ---------------------------------------------------------------- 替换

def _run_bounds(runs):
    bounds = []
    pos = 0
    for run in runs:
        text = run.text or ""
        bounds.append((pos, pos + len(text)))
        pos += len(text)
    return bounds


def _replace_in_paragraph(paragraph, resolver, warnings=None, touched=None):
    """按下标重建各 run 的文本：占位符换成值，固定文案留在原 run 里保格式。

    关键点：绝不把整段文本塞进第一个 run。占位符在 Word 里被拆成多个 run 时，
    值写回占位符起点所在的 run，其余 run 只删掉自己覆盖的占位符片段，
    段落里「同学：」这类固定文案仍留在原来那个 run，自带字体/字号不受影响。
    """
    runs = paragraph.runs
    if not runs:
        return False
    full = "".join(run.text or "" for run in runs)
    if "{{" not in full:
        return False
    matches = list(TOKEN_RE.finditer(full))
    if not matches:
        return False

    spans = []
    values = []
    for m in matches:
        value = resolver(m.group(1).strip())
        spans.append((m.start(), m.end()))
        values.append("" if value is None else value)

    bounds = _run_bounds(runs)
    owners = []
    split = False
    for start, end in spans:
        owner = None
        for i, (b_start, b_end) in enumerate(bounds):
            if b_start <= start < b_end:
                owner = i
                if end > b_end:
                    split = True
                break
        if owner is None:
            split = True
        owners.append(owner)

    for i, run in enumerate(runs):
        b_start, b_end = bounds[i]
        text = run.text or ""
        inserts = sorted((spans[k][0], values[k]) for k in range(len(spans))
                         if owners[k] == i)
        out = []
        pos = b_start
        ins = 0
        while pos < b_end:
            while ins < len(inserts) and inserts[ins][0] == pos:
                out.append(inserts[ins][1])
                ins += 1
            if any(s <= pos < e for s, e in spans):
                pos += 1
                continue
            out.append(text[pos - b_start])
            pos += 1
        while ins < len(inserts) and inserts[ins][0] == pos:
            out.append(inserts[ins][1])
            ins += 1
        new_text = "".join(out)
        if new_text != text:
            run.text = new_text
        if inserts and touched is not None:
            touched.append(run)

    if split and warnings is not None:
        warnings.append("占位符跨 run 已合并")
    return True


def replace_placeholders(doc, resolver, warnings=None, touched=None):
    """全文档替换，返回被处理的段落数；touched 收集写入过值的 run（供强制字体用）。"""
    count = 0
    for paragraph in list(iter_all_paragraphs(doc)):
        try:
            if _replace_in_paragraph(paragraph, resolver, warnings, touched):
                count += 1
        except Exception as exc:
            log.warning("段落替换失败：%s", exc)
    return count


# ---------------------------------------------------------------- 背景

def _remove_element(el):
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def strip_background(doc):
    """移除模板背景：文档背景色、页眉页脚图片、正文浮动/衬于文字下方图片。

    只删图片元素，文字与格式一律不动；没有背景时静默跳过。
    """
    removed = 0
    try:
        for el in list(doc.element.xpath(".//w:background")):
            _remove_element(el)
            removed += 1
    except Exception:
        pass

    for hf in _hf_parts(doc):
        try:
            for el in list(hf._element.xpath(".//w:drawing | .//w:pict | .//w:object")):
                _remove_element(el)
                removed += 1
        except Exception:
            continue

    try:
        body = doc.element.body
        for el in list(body.xpath(".//w:pict")):
            _remove_element(el)
            removed += 1
        for el in list(body.xpath(".//w:drawing")):
            anchor = el.find(qn("wp:anchor"))
            if anchor is None:
                continue
            behind = anchor.get("behindDoc") in ("1", "true")
            wrap_none = anchor.find(qn("wp:wrapNone")) is not None
            if behind or wrap_none:
                _remove_element(el)
                removed += 1
    except Exception as exc:
        log.warning("移除正文背景图失败：%s", exc)

    log.info("背景清理完成，移除图片元素 %d 个", removed)
    return removed


def template_has_background(doc):
    """模板是否已带背景图（页眉图片、文档背景或衬于文字下方的浮动图）。"""
    try:
        if doc.element.xpath(".//w:background"):
            return True
    except Exception:
        pass
    for hf in _hf_parts(doc):
        try:
            if hf._element.xpath(".//w:drawing | .//w:pict"):
                return True
        except Exception:
            continue
    try:
        for el in doc.element.body.xpath(".//w:drawing"):
            anchor = el.find(qn("wp:anchor"))
            if anchor is None:
                continue
            if anchor.get("behindDoc") in ("1", "true"):
                return True
    except Exception:
        pass
    return False


def _unique_media_name(doc, ext, prefix="cert_bg"):
    existing = set()
    try:
        for part in doc.part.package.iter_parts():
            existing.add(str(part.partname))
    except Exception:
        pass
    index = 1
    while True:
        name = "/word/media/%s_%d%s" % (prefix, index, ext)
        if name not in existing:
            return name
        index += 1


def insert_background(doc, image_path):
    """模板无背景时，把背景图按 wp:anchor + wrapNone + behindDoc 插入页眉。

    EMU 换算：1 cm = 360000 EMU，页面尺寸直接取 section 的 page_width/height。
    """
    if not image_path or not os.path.isfile(image_path):
        raise ValueError("背景图不存在：%s" % image_path)
    ext = os.path.splitext(image_path)[1].lower()
    content_type = _IMAGE_TYPES.get(ext)
    if content_type is None:
        raise ValueError("不支持的背景图格式 %s，请使用 png/jpg/bmp" % ext)

    with open(image_path, "rb") as f:
        blob = f.read()

    section = doc.sections[0]
    header = section.header
    header.is_linked_to_previous = False
    header_part = header.part

    partname = PackURI(_unique_media_name(doc, ext))
    image_part = Part(partname, content_type, blob, doc.part.package)
    r_id = header_part.relate_to(image_part, RT.IMAGE)

    page_cx = int(section.page_width.emu)
    page_cy = int(section.page_height.emu)
    cx, cy, off_x, off_y = _fit_cover(image_path, page_cx, page_cy)

    drawing_xml = (
        '<w:drawing %s>'
        '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        'relativeHeight="0" behindDoc="1" locked="1" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>{offx}</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>{offy}</wp:posOffset></wp:positionV>'
        '<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        '<wp:docPr id="{pid}" name="CertBackground"/>'
        '<wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic>'
        '<pic:nvPicPr><pic:cNvPr id="0" name="cert_bg"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:off x="{offx}" y="{offy}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        '</pic:pic></a:graphicData></a:graphic>'
        '</wp:anchor></w:drawing>'
    ) % nsdecls("w", "wp", "a", "pic", "r")

    xml = drawing_xml.format(cx=cx, cy=cy, rid=r_id, pid=9001, offx=off_x, offy=off_y)
    element = parse_xml(xml)

    paragraphs = header.paragraphs
    target = paragraphs[0] if paragraphs else header.add_paragraph()
    run = target.runs[0] if target.runs else target.add_run()
    run._r.append(element)
    log.info("已插入背景图：%s（%sx%s EMU，偏移 %s,%s）", image_path, cx, cy, off_x, off_y)
    return True


# ---------------------------------------------------------------- 印章

EMU_PER_MM = 36000


def _seal_paragraph(header):
    """印章挂在页眉里（每页都有），但必须保证这一页没有文字被挤动。

    页眉第一段可能已被背景图占着，直接复用；没有段落时补一个空段。
    """
    paragraphs = header.paragraphs
    return paragraphs[0] if paragraphs else header.add_paragraph()


def insert_seal(doc, image_path, center_x=0.80, center_y=0.76, size_mm=40.0):
    """把印章按「浮于文字上方」插到页面指定位置（每页都盖同一个章）。

    - 位置用页宽/页高比例记录，换纸张规格或横竖方向时仍落在相对同一处；
    - 尺寸按毫米给（默认 40mm），与预览里的「大小」一致；
    - behindDoc="0"：印章压字，符合盖章的视觉；wrapNone 不参与排版，不会挤动正文。
    """
    if not image_path or not os.path.isfile(image_path):
        raise ValueError("印章图不存在：%s" % image_path)
    ext = os.path.splitext(image_path)[1].lower()
    content_type = _IMAGE_TYPES.get(ext)
    if content_type is None:
        raise ValueError("不支持的印章图格式 %s，请使用 png/jpg/bmp" % ext)

    with open(image_path, "rb") as f:
        blob = f.read()

    section = doc.sections[0]
    page_cx = int(section.page_width.emu)
    page_cy = int(section.page_height.emu)

    pixel = _image_size(image_path)
    ratio = (float(pixel[0]) / float(pixel[1])) if (pixel and pixel[1]) else 1.0
    try:
        size_mm = float(size_mm)
    except (TypeError, ValueError):
        size_mm = 40.0
    size_mm = max(10.0, min(150.0, size_mm))

    cx = min(page_cx, int(round(size_mm * EMU_PER_MM)))
    cy = max(1, min(page_cy, int(round(cx / ratio if ratio else cx))))
    cx = max(1, int(round(cy * ratio))) if ratio else cx

    try:
        fx = float(center_x)
        fy = float(center_y)
    except (TypeError, ValueError):
        fx, fy = 0.80, 0.76
    fx = max(0.0, min(1.0, fx))
    fy = max(0.0, min(1.0, fy))

    off_x = int(round(fx * page_cx - cx / 2.0))
    off_y = int(round(fy * page_cy - cy / 2.0))
    off_x = max(0, min(page_cx - cx, off_x))
    off_y = max(0, min(page_cy - cy, off_y))

    header = section.header
    header.is_linked_to_previous = False
    header_part = header.part

    partname = PackURI(_unique_media_name(doc, ext, prefix="cert_seal"))
    image_part = Part(partname, content_type, blob, doc.part.package)
    r_id = header_part.relate_to(image_part, RT.IMAGE)

    drawing_xml = (
        '<w:drawing %s>'
        '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        'relativeHeight="251658240" behindDoc="0" locked="1" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>{offx}</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>{offy}</wp:posOffset></wp:positionV>'
        '<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        '<wp:docPr id="{pid}" name="CertSeal"/>'
        '<wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic>'
        '<pic:nvPicPr><pic:cNvPr id="0" name="cert_seal"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:off x="{offx}" y="{offy}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        '</pic:pic></a:graphicData></a:graphic>'
        '</wp:anchor></w:drawing>'
    ) % nsdecls("w", "wp", "a", "pic", "r")

    xml = drawing_xml.format(cx=cx, cy=cy, rid=r_id, pid=9002, offx=off_x, offy=off_y)
    element = parse_xml(xml)

    target = _seal_paragraph(header)
    run = target.runs[0] if target.runs else target.add_run()
    run._r.append(element)
    log.info("已插入印章：%s（%d×%d EMU ≈ %.0fmm 宽，中心 %.2f/%.2f，偏移 %s,%s）",
             image_path, cx, cy, size_mm, fx, fy, off_x, off_y)
    return True
