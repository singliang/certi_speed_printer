# -*- coding: utf-8 -*-
"""config/config.ini 读写：自动生成、缺失补全、只读目录降级。

约定（见提示词第 4 节）：
- 启动时检查 EXE 同目录 config/config.ini，不存在则创建
- 已存在则读取，缺失项补全默认值并回写（向前兼容）
- 目录只读时：不崩溃，降级为内存配置，写日志并由界面提示
"""

import configparser
import logging
import os

from path_util import (
    ensure_dir,
    get_app_dir,
    get_config_dir,
    get_config_path,
    get_legacy_template_dir,
    get_user_template_dir,
    is_dir_writable,
)

log = logging.getLogger(__name__)

# 顺序与注释即最终生成的 ini 结构；注释单独成行，避免 configparser 把行内注释吃进值里
DEFAULT_CONFIG = [
    ("paths", [
        ("excel_dir", "", "# 导入 Excel 目录（每次导入后自动更新为最后选的目录），留空 = EXE 所在目录"),
        ("export_dir", "", "# 默认导出位置（每次导出后自动更新为最后选的目录），留空 = EXE 所在目录"),
        ("template_dir", "", "# 模板目录，留空 = 程序目录/templates"),
        ("background_dir", "", "# 背景图目录，留空 = EXE 所在目录"),
        ("seal_dir", "", "# 印章图目录，留空 = EXE 所在目录/印章（没有该目录时用 EXE 所在目录）"),
    ]),
    ("template", [
        ("default_template", "default_template.docx", "# 默认模板文件名"),
        ("last_template", "", "# 上次打开的模板完整路径（下次启动默认打开它）"),
        ("include_background", "true", "# 默认是否带背景"),
        ("background_image", "", "# 最近选用的背景图（打印预览「添加背景」会写入）"),
        ("default_issuer", "天台县外国语学校", "# 默认颁奖单位：表格里没有该列或留空时用它"),
        ("force_font", "false", "# 强制统一字体（默认关，仅作用于含占位符的段落）"),
        ("font_name", "宋体", "# 强制字体名称"),
        ("font_size", "16", "# 强制字号（磅）"),
    ]),
    ("page", [
        ("spec", "std_16k", "# std_16k(185x260mm，默认) / big_16k(195x270mm)"),
        ("orientation", "landscape", "# landscape(横向) / portrait(纵向)，默认横向"),
        ("force_spec", "false", "# 模板尺寸不符时是否强制改写（方向始终按上面的设置执行）"),
    ]),
    ("seal", [
        ("image", "", "# 最近选用的印章图（主界面「印章」下拉与预览「选择印章」都会写入）"),
        ("enabled", "false", "# 是否加印章：true = 导出/打印带印章，false = 无印章"),
        ("size_mm", "40", "# 印章宽度（毫米），默认 4cm"),
        ("x", "0.80", "# 印章中心横向位置（占页宽比例 0~1）"),
        ("y", "0.76", "# 印章中心纵向位置（占页高比例 0~1）"),
    ]),
    ("export", [
        ("default_format", "DOCX", "# DOCX / PDF / BOTH"),
        ("pdf_mode", "merge", "# 导出 PDF 的方式：merge = 合并成一个文件，split = 每位学生一个文件"),
    ]),
    ("print", [
        ("copies", "1", "# 默认打印份数"),
        ("printer", "", "# 上次用的打印机（打印对话框里选过后自动记录，留空 = 系统默认）"),
        ("keep_temp", "false", "# 是否保留临时 docx（排查用）"),
    ]),
    ("wps", [
        ("enabled", "auto", "# auto / true / false"),
        ("exe_path", "", "# 手动指定 wps.exe（留空=自动探测），适合装了多个版本/精简版没有 COM"),
        ("task_delay_ms", "500", "# 批量任务间隔毫秒，防 WPS 进程残留"),
        ("allow_word_fallback", "false", "# WPS 探测失败时是否退回 Word.Application（默认关）"),
    ]),
    ("ui", [
        ("window_width", "1200", "# 主窗口初始宽度"),
        ("window_height", "800", "# 主窗口初始高度"),
    ]),
    ("placeholder", [
        ("mapping_json", "{}", "# 占位符→字段映射（JSON），由界面自动维护"),
    ]),
    ("app", [
        ("version", "", "# 配置文件版本：程序启动时自动写入当前版本，勿手改"),
    ]),
]


class ConfigManager:
    def __init__(self, path: str = None):
        self.path = path or get_config_path()
        self.cp = configparser.ConfigParser(interpolation=None, allow_no_value=False)
        self.readonly = False       # True = 内存配置，无法落盘
        self.readonly_reason = ""
        self._loaded = False

    # ---------- 读 ----------
    def load(self) -> "ConfigManager":
        ensure_dir(os.path.dirname(self.path))
        exists = os.path.isfile(self.path)
        if exists:
            try:
                self.cp.read(self.path, encoding="utf-8")
            except Exception as exc:  # 文件损坏
                log.warning("config.ini 解析失败，使用默认配置：%s", exc)
                self.readonly = True
                self.readonly_reason = "配置文件损坏，已使用默认配置"
        # 补全缺失项
        changed = self._ensure_defaults()
        # 配置里记录当前版本：换新版 EXE 后自动刷新
        try:
            from app_version import APP_VERSION as _ver
        except Exception:
            _ver = ""
        if _ver and self.cp.get("app", "version", fallback="") != _ver:
            self.cp.set("app", "version", _ver)
            changed = True
        if not exists or changed:
            self.save()
        self._loaded = True
        return self

    def _ensure_defaults(self) -> bool:
        changed = False
        for section, items in DEFAULT_CONFIG:
            if not self.cp.has_section(section):
                self.cp.add_section(section)
                changed = True
            for key, default, _comment in items:
                if not self.cp.has_option(section, key):
                    self.cp.set(section, key, default)
                    changed = True
        return changed

    # ---------- 写 ----------
    def save(self) -> bool:
        """写盘；失败则降级为内存配置，不抛异常。"""
        if self.readonly:
            return False
        target_dir = os.path.dirname(self.path)
        if not ensure_dir(target_dir) or not is_dir_writable(target_dir):
            self.readonly = True
            self.readonly_reason = "配置目录不可写，本次使用默认配置"
            log.warning("配置目录不可写：%s", target_dir)
            return False
        try:
            self._write_with_comments()
            return True
        except Exception as exc:
            self.readonly = True
            self.readonly_reason = "配置保存失败，本次使用默认配置"
            log.warning("配置保存失败：%s", exc)
            return False

    def _write_with_comments(self):
        """按 DEFAULT_CONFIG 顺序带注释写出，保留用户已有值。"""
        lines = ["; 证书/奖状速打 配置文件（程序首次运行自动生成，可手工修改）", ""]
        for section, items in DEFAULT_CONFIG:
            lines.append("[%s]" % section)
            for key, default, comment in items:
                if comment:
                    lines.append(comment)
                value = self.cp.get(section, key, fallback=default)
                lines.append("%s = %s" % (key, value))
            lines.append("")
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
        os.replace(tmp, self.path)

    # ---------- 取值 ----------
    def get(self, section: str, key: str, fallback: str = "") -> str:
        try:
            return self.cp.get(section, key, fallback=fallback)
        except Exception:
            return fallback

    def get_bool(self, section: str, key: str, fallback: bool = True) -> bool:
        try:
            return self.cp.getboolean(section, key, fallback=fallback)
        except Exception:
            return fallback

    def get_int(self, section: str, key: str, fallback: int = 0) -> int:
        try:
            return self.cp.getint(section, key, fallback=fallback)
        except Exception:
            return fallback

    def set(self, section: str, key: str, value: str, save: bool = True):
        if not self.cp.has_section(section):
            self.cp.add_section(section)
        self.cp.set(section, key, str(value))
        if save:
            self.save()

    def update(self, values: dict, save: bool = True) -> bool:
        """批量写值：{(section, key): value}，只落盘一次；返回是否写盘成功。"""
        for (section, key), value in values.items():
            if not self.cp.has_section(section):
                self.cp.add_section(section)
            self.cp.set(section, key, str(value))
        return self.save() if save else True

    # ---------- 路径解析 ----------
    def resolve_dir(self, section: str, key: str, default_dir: str) -> str:
        """配置为空时回退默认目录，并保证目录存在。"""
        raw = (self.get(section, key, "") or "").strip().strip('"')
        path = raw or default_dir
        ensure_dir(path)
        return path

    def excel_dir(self) -> str:
        return self.resolve_dir("paths", "excel_dir", get_app_dir())

    def export_dir(self) -> str:
        return self.resolve_dir("paths", "export_dir", get_app_dir())

    # ---------- 最后选的目录 = 默认目录 ----------
    def _save_dir_of(self, key: str, file_path: str):
        """把所选文件所在目录直接写进 ini；目录无效或写盘失败都不影响主流程。"""
        folder = ""
        try:
            folder = os.path.dirname(os.path.abspath(file_path)) if file_path else ""
        except Exception:
            folder = ""
        if not folder or not os.path.isdir(folder):
            return
        if (self.get("paths", key, "") or "").strip().strip('"') == folder:
            return
        self.set("paths", key, folder)

    def remember_excel_dir(self, file_path: str):
        """导入名单后：该文件所在目录就是新的默认导入目录（[paths] excel_dir）。"""
        self._save_dir_of("excel_dir", file_path)

    def remember_export_dir(self, file_path: str):
        """导出文件后：该文件所在目录就是新的默认导出位置（[paths] export_dir）。"""
        self._save_dir_of("export_dir", file_path)

    def pdf_mode(self) -> str:
        """导出 PDF 的方式：merge（合并成一个）/ split（每位学生一个）。"""
        raw = (self.get("export", "pdf_mode", "merge") or "").strip().lower()
        return raw if raw in ("merge", "split") else "merge"

    def template_dir(self) -> str:
        """模板目录：配置优先；留空用程序目录/templates，不可写时回退旧 APPDATA 目录。"""
        raw = (self.get("paths", "template_dir", "") or "").strip().strip('"')
        if raw:
            ensure_dir(raw)
            return raw
        primary = get_user_template_dir()
        if ensure_dir(primary) and is_dir_writable(primary):
            return primary
        legacy = get_legacy_template_dir()
        ensure_dir(legacy)
        log.warning("程序目录/templates 不可写，模板目录回退到：%s", legacy)
        return legacy

    def background_dir(self) -> str:
        """背景图目录：配置优先；留空时优先用「程序目录\\背景」，没有就用程序目录。"""
        raw = (self.get("paths", "background_dir", "") or "").strip().strip('"')
        if raw:
            ensure_dir(raw)
            return raw
        bundled = os.path.join(get_app_dir(), "背景")
        if os.path.isdir(bundled):
            return bundled
        return get_app_dir()

    def seal_dir(self) -> str:
        """印章图目录：配置优先；留空时优先用「程序目录\\印章」，没有就用程序目录。"""
        raw = (self.get("paths", "seal_dir", "") or "").strip().strip('"')
        if raw:
            ensure_dir(raw)
            return raw
        bundled = os.path.join(get_app_dir(), "印章")
        if os.path.isdir(bundled):
            return bundled
        return get_app_dir()

    def seal_position(self):
        """印章中心位置（页宽/页高比例），非法值回退右下角。"""
        def _frac(key, default):
            try:
                value = float(self.get("seal", key, "") or default)
            except (TypeError, ValueError):
                return default
            return max(0.0, min(1.0, value))
        return (_frac("x", 0.80), _frac("y", 0.76))

    def seal_size_mm(self) -> float:
        """印章宽度（mm），默认 4cm，限制在 10~150mm。"""
        try:
            value = float(self.get("seal", "size_mm", "40") or 40)
        except (TypeError, ValueError):
            return 40.0
        return max(10.0, min(150.0, value))

    def seal_enabled(self) -> bool:
        return self.get_bool("seal", "enabled", False)

    def app_dir(self) -> str:
        return get_app_dir()

    def config_dir(self) -> str:
        return get_config_dir()
