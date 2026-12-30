# -*- coding: utf-8 -*-
"""Excel 名单解析：xlsx/xls/csv → 表头 + 数据行 + 字段自动识别。

约定（见提示词第 6 节）：
- 表头中英文模糊匹配，缺“姓名”“奖项”明确报错
- 跳过空行与“合计/总计”行
- 所有值强制 str()，处理 None/NaN，长编号不出现科学计数法
- 一行一份证书
"""

import csv
import datetime
import logging
import os
import re

log = logging.getLogger(__name__)

# 规范字段
FIELDS = ("name", "award", "class", "issuer", "year", "month", "day")
FIELD_LABELS = {
    "name": "姓名",
    "award": "奖项",
    "class": "班级",
    "issuer": "颁发单位",
    "year": "年",
    "month": "月",
    "day": "日",
    "date": "日期",
}
# 表头别名（全部小写，去空白与标点后比较）
HEADER_ALIASES = {
    "name": ["姓名", "名字", "获奖人", "获奖学生", "学生姓名", "学生", "人员", "name", "student"],
    "award": ["奖项", "奖项名称", "获奖名称", "获奖项目", "荣誉称号", "荣誉", "奖名", "award", "prize", "honor"],
    "class": ["班级", "班别", "班次", "所在班级", "班级名称", "班", "class", "grade"],
    "issuer": ["颁发单位", "颁奖单位", "发证单位", "颁发机构", "颁发部门", "单位", "学校", "issuer", "organization"],
    "year": ["年", "年份", "year"],
    "month": ["月", "月份", "month"],
    "day": ["日", "天", "day"],
    "date": ["日期", "颁发日期", "发证日期", "date"],
}
DEFAULT_ISSUER = "星辰实验学校"
SKIP_ROW_WORDS = ("合计", "总计", "小计", "汇总", "注：", "备注")

REQUIRED_FIELDS = ("name", "award")
# 有默认值的字段：缺列不报错（颁发单位取配置默认值，日期取当天）
DEFAULTED_FIELDS = ("issuer", "year", "month", "day", "date")


class ParseError(Exception):
    """解析失败，消息可直接展示给用户。"""


class ParseResult:
    def __init__(self, headers, rows, detected, skipped_rows, source):
        self.headers = headers            # list[str] 原始表头
        self.rows = rows                  # list[dict[str, str]]
        self.detected = detected          # dict 字段 → 表头
        self.skipped_rows = skipped_rows  # int
        self.source = source              # 文件路径

    @property
    def record_count(self):
        return len(self.rows)


# ---------------- 底层读取 ----------------

def _read_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        out = []
        for row in ws.iter_rows(values_only=True):
            out.append([_cell_to_text(v) for v in row])
        return out
    finally:
        wb.close()


def _read_xls(path):
    try:
        import xlrd
    except ImportError:
        raise ParseError(
            "读取 .xls 需要 xlrd 组件，当前环境缺失。请把文件另存为 .xlsx 后重试。"
        )
    book = xlrd.open_workbook(path)
    sheet = book.sheet_by_index(0)
    out = []
    for r in range(sheet.nrows):
        out.append([_xlrd_cell_to_text(sheet.cell(r, c)) for c in range(sheet.ncols)])
    return out


def _xlrd_cell_to_text(cell):
    import xlrd
    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            dt = xlrd.xldate_as_datetime(cell.value, 0)
            return dt.strftime("%Y-%m-%d")
        except Exception:
            return str(cell.value)
    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return ""
    return _number_to_text(cell.value)


def _read_csv(path):
    for enc in ("utf-8-sig", "gbk", "utf-16", "utf-8"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                sample = f.read(4096)
                f.seek(0)
                delimiter = ","
                if sample.count("\t") > sample.count(","):
                    delimiter = "\t"
                return [[_cell_to_text(c) for c in row]
                        for row in csv.reader(f, delimiter=delimiter)]
        except UnicodeDecodeError:
            continue
        except Exception as exc:
            raise ParseError("读取 CSV 失败：%s" % exc)
    raise ParseError("CSV 编码无法识别，请另存为 UTF-8 或 .xlsx 后重试。")


def _number_to_text(value):
    """数字转字符串：整数不带 .0，长编号不出科学计数法。"""
    if isinstance(value, bool):
        return "是" if value else "否"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value != value:      # NaN
            return ""
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        text = format(value, ".15f").rstrip("0").rstrip(".")
        return text or "0"
    return value


def _cell_to_text(value):
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, (int, float)):
        return _number_to_text(value)
    return str(value).strip()


# ---------------- 表头识别 ----------------

def _norm(text):
    text = str(text or "").strip().lower()
    text = re.sub(r"[\s\u3000:：()（）\[\]【】*\-_/]+", "", text)
    return text


def detect_fields(headers):
    """返回 {字段: 表头}，按别名词典模糊匹配（精确优先，其次包含）。"""
    detected = {}
    normed = [(h, _norm(h)) for h in headers if h]
    for field, aliases in HEADER_ALIASES.items():
        found = None
        for header, norm_header in normed:
            if norm_header in aliases:
                found = header
                break
        if found is None:
            for header, norm_header in normed:
                if any(alias in norm_header for alias in aliases if len(alias) > 1):
                    found = header
                    break
        if found is not None and found not in detected.values():
            detected[field] = found
    return detected


def field_for_header(header):
    """单个表头对应的规范字段（认不出来返回 None），用于「列 → 字段」反查。"""
    for field in detect_fields([header]):
        return field
    return None


def missing_required(detected, required=None):
    """required 为 None 时用内置必填（姓名、奖项）。"""
    required = REQUIRED_FIELDS if required is None else tuple(required)
    return [FIELD_LABELS[f] for f in required if f not in detected]


# ---------------- 对外入口 ----------------

def parse_excel(path: str, required_fields=None) -> ParseResult:
    if not path or not os.path.isfile(path):
        raise ParseError("文件不存在：%s" % path)
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        raw = _read_xlsx(path)
    elif ext == ".xls":
        raw = _read_xls(path)
    elif ext == ".csv":
        raw = _read_csv(path)
    else:
        raise ParseError("不支持的文件类型 %s，请使用 .xlsx / .xls / .csv" % ext)

    # 定位表头行：前 10 行中第一行含 >=2 个非空单元格
    header_index = None
    for i, row in enumerate(raw[:10]):
        non_empty = [c for c in row if str(c).strip()]
        if len(non_empty) >= 2:
            header_index = i
            break
    if header_index is None:
        raise ParseError("表格为空或没有可识别的表头行。")

    headers = []
    used = {}
    for i, cell in enumerate(raw[header_index]):
        name = str(cell).strip() or "列%d" % (i + 1)
        if name in used:
            used[name] += 1
            name = "%s(%d)" % (name, used[name])
        else:
            used[name] = 1
        headers.append(name)

    detected = detect_fields(headers)
    missing = missing_required(detected, required_fields)
    if missing:
        raise ParseError(
            "未识别到必需列：%s。\n当前表头：%s\n\n"
            "（必填列按当前模板用到的占位符判断；颁发单位、日期可以没有，"
            "缺失时用默认值）" % ("、".join(missing),
                                  "、".join(h for h in headers if h))
        )

    rows = []
    skipped = 0
    for raw_row in raw[header_index + 1:]:
        values = list(raw_row) + [""] * (len(headers) - len(raw_row))
        record = {headers[i]: str(values[i]).strip() for i in range(len(headers))}
        if not any(record.values()):
            skipped += 1
            continue
        first_text = str(values[0]).strip()
        if first_text.startswith(SKIP_ROW_WORDS):
            skipped += 1
            continue
        rows.append(record)

    if not rows:
        raise ParseError("表头识别成功，但没有可用的数据行。")

    log.info("解析 Excel：%s，数据 %d 行，跳过 %d 行", path, len(rows), skipped)
    return ParseResult(headers, rows, detected, skipped, path)


def build_defaults(today=None, default_issuer=None):
    """缺失字段的默认值：颁发单位取配置默认值，日期取当天。"""
    today = today or datetime.date.today()
    issuer = (default_issuer or "").strip() or DEFAULT_ISSUER
    return {
        "issuer": issuer,
        "year": str(today.year),
        "month": str(today.month),
        "day": str(today.day),
    }


def rows_to_records(rows, detected, today=None, default_issuer=None):
    """把原始行转成规范记录列表 [{name,award,issuer,year,month,day}]。

    每条记录额外带 `_cols`（表头 → 单元格原文），供占位符按「Excel 列名」
    取值：模板里写 {{辅导教师}} 而表格有「辅导教师」列时能直接取到。
    """
    defaults = build_defaults(today, default_issuer)
    records = []
    for row in rows:
        rec = {}
        for field in FIELDS:
            header = detected.get(field)
            value = str(row.get(header, "")).strip() if header else ""
            rec[field] = value
        for key, value in defaults.items():
            if not rec.get(key):
                rec[key] = value
        # 日期列（若有）优先覆盖年月日
        date_header = detected.get("date")
        if date_header:
            parsed = _split_date(row.get(date_header, ""))
            if parsed:
                rec["year"], rec["month"], rec["day"] = parsed
        rec["_cols"] = {str(k): str(v or "").strip() for k, v in row.items()}
        records.append(rec)
    return records


def _split_date(text):
    text = str(text or "").strip()
    if not text:
        return None
    m = re.search(r"(\d{4})\s*[-/年.]\s*(\d{1,2})\s*[-/月.]\s*(\d{1,2})", text)
    if m:
        return m.group(1), str(int(m.group(2))), str(int(m.group(3)))
    m = re.match(r"^(\d{4})(\d{2})(\d{2})$", text)
    if m:
        return m.group(1), str(int(m.group(2))), str(int(m.group(3)))
    return None
