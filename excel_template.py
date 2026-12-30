# -*- coding: utf-8 -*-
"""按模板占位符生成 Excel 导入模板。

只负责写文件：表头直接用模板里的占位符名（一个占位符一列），
加一行示例说明放第二个工作表，避免示例数据被当成名单导进去。
"""

import logging
import os

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

log = logging.getLogger(__name__)

HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
HEADER_FONT = Font(name="宋体", size=11, bold=True)
BODY_FONT = Font(name="宋体", size=11)
THIN = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def build_template(xlsx_path, columns, notes=None, source_template=None):
    """写一个可被 excel_parser 识别的导入模板。

    columns: [(表头文字, 字段键, 对应占位符)]，顺序即列顺序。
    notes:   额外说明行（写进「填写说明」工作表）。
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "名单"

    for index, (label, field, token) in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=index, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
        width = max(10, min(28, max(len(label) * 2 + 4, 12)))
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    # 数据区预留边框，填多少行都不会挤在一起
    for row in range(2, 42):
        for index in range(1, len(columns) + 1):
            ws.cell(row=row, column=index).font = BODY_FONT
            ws.cell(row=row, column=index).border = BORDER

    guide = wb.create_sheet("填写说明")
    lines = [
        "本表由「证书/奖状速打」按所选 Word 模板里的 {{占位符}} 自动生成。",
        "第 1 行是表头，请勿改名或删除；从第 2 行开始逐条填写获奖人。",
        "表头即占位符名，列数与顺序跟模板一致；没有必填列，缺哪列在哪行映射上标红。",
        "",
        "各列含义：",
    ]
    for label, field, token in columns:
        lines.append("    %s ← 模板占位符 {{%s}}" % (label, token))
    if notes:
        lines.append("")
        lines.extend(notes)
    if source_template:
        lines.append("")
        lines.append("源模板：%s" % os.path.basename(source_template))
    for row, text in enumerate(lines, start=1):
        cell = guide.cell(row=row, column=1, value=text)
        cell.font = BODY_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=False)
    guide.column_dimensions["A"].width = 72

    parent = os.path.dirname(os.path.abspath(xlsx_path))
    if parent and not os.path.isdir(parent):
        os.makedirs(parent, exist_ok=True)
    wb.save(xlsx_path)
    log.info("已生成 Excel 导入模板：%s（%d 列）", xlsx_path, len(columns))
    return xlsx_path
