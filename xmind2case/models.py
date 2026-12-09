"""转换器使用的内部数据模型。"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path


class XMindConversionError(Exception):
    """可以直接展示给用户的转换错误。"""


class XMindParseError(XMindConversionError):
    """XMind 文件无法读取或结构不受支持。"""


class ExportError(XMindConversionError):
    """Excel 文件生成失败。"""


@dataclass(slots=True)
class Topic:
    """XMind 中的一个主题节点。"""

    title: str
    children: list["Topic"] = field(default_factory=list)


@dataclass(slots=True)
class Sheet:
    """XMind 中的一个画布（工作表）。"""

    name: str
    root: Topic


@dataclass(slots=True)
class ParsedWorkbook:
    """解析后的 XMind 文件。"""

    source_path: Path
    sheets: list[Sheet]
    source_format: str


@dataclass(frozen=True, slots=True)
class ConversionSummary:
    """一次 Excel 导出的结果摘要。"""

    output_path: Path
    sheet_count: int
    case_count: int
    merged_range_count: int
