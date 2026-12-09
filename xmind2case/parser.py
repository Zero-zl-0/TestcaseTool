"""解析 XMind 文件。

同时支持：
* XMind 2020 及更新版本的 ``content.json``；
* XMind 8 / XMind 2013 等旧版本的 ``content.xml``。
"""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any, Iterable
from xml.etree import ElementTree as ET

from .models import ParsedWorkbook, Sheet, Topic, XMindParseError

_MAX_CONTENT_BYTES = 200 * 1024 * 1024
_PLACEHOLDER_TITLE = "（未命名）"


def parse_xmind(path: str | Path) -> ParsedWorkbook:
    """读取 ``.xmind`` 文件并返回所有画布的主题树。"""

    source = Path(path)
    if not source.exists():
        raise XMindParseError(f"找不到文件：{source}")
    if not source.is_file():
        raise XMindParseError(f"请选择一个 XMind 文件，而不是文件夹：{source}")

    try:
        archive = zipfile.ZipFile(source, "r")
    except (zipfile.BadZipFile, OSError) as exc:
        raise XMindParseError(
            "无法打开该 XMind 文件。请确认文件未损坏，且确实为 .xmind 格式。"
        ) from exc

    with archive:
        members = _find_content_members(archive)
        if not members:
            raise XMindParseError(
                "该文件中没有找到 content.json 或 content.xml，"
                "它可能不是有效的 XMind 文件，或文件已受密码保护。"
            )

        errors: list[str] = []
        for member_name, loader, label in members:
            try:
                sheets, source_format = loader(_read_member(archive, member_name))
                if not sheets:
                    raise XMindParseError("文件中没有找到可读取的画布。")
                return ParsedWorkbook(
                    source_path=source,
                    sheets=sheets,
                    source_format=source_format,
                )
            except Exception as exc:  # 损坏的 JSON/XML 继续尝试另一种格式
                errors.append(f"{label}：{_short_error(exc)}")

    detail = "；".join(errors)
    raise XMindParseError(
        "无法从该 XMind 文件中读取主题内容。"
        + (f"\n\n详细信息：{detail}" if detail else "")
    )


def _find_content_members(
    archive: zipfile.ZipFile,
) -> list[tuple[str, Any, str]]:
    """按优先级寻找可用的内容文件。"""

    names = archive.namelist()
    normalized = {name.replace("\\", "/").lstrip("./"): name for name in names}
    result: list[tuple[str, Any, str]] = []

    json_name = normalized.get("content.json")
    if json_name is None:
        json_name = next(
            (
                original
                for clean, original in normalized.items()
                if clean.rsplit("/", 1)[-1].lower() == "content.json"
            ),
            None,
        )
    if json_name is not None:
        result.append((json_name, _parse_content_json, "content.json"))

    xml_name = normalized.get("content.xml")
    if xml_name is None:
        xml_name = next(
            (
                original
                for clean, original in normalized.items()
                if clean.rsplit("/", 1)[-1].lower() == "content.xml"
            ),
            None,
        )
    if xml_name is not None:
        result.append((xml_name, _parse_content_xml, "content.xml"))

    return result


def _read_member(archive: zipfile.ZipFile, name: str) -> bytes:
    info = archive.getinfo(name)
    if info.file_size > _MAX_CONTENT_BYTES:
        raise XMindParseError("XMind 内容文件过大，无法处理。")
    try:
        return archive.read(name)
    except RuntimeError as exc:
        raise XMindParseError("该 XMind 文件已加密，无法读取。") from exc


# ---------------------------------------------------------------------------
# XMind 2020+ (content.json)
# ---------------------------------------------------------------------------


def _parse_content_json(raw: bytes) -> tuple[list[Sheet], str]:
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise XMindParseError("content.json 格式无效。") from exc

    if isinstance(data, dict):
        if isinstance(data.get("sheets"), list):
            raw_sheets = data["sheets"]
        elif isinstance(data.get("rootTopic"), dict):
            raw_sheets = [data]
        else:
            raise XMindParseError("content.json 中缺少画布数据。")
    elif isinstance(data, list):
        raw_sheets = data
    else:
        raise XMindParseError("content.json 的结构不受支持。")

    sheets: list[Sheet] = []
    for index, raw_sheet in enumerate(raw_sheets, start=1):
        if not isinstance(raw_sheet, dict):
            continue
        root_data = raw_sheet.get("rootTopic")
        if not isinstance(root_data, dict):
            continue
        root = _topic_from_json(root_data)
        sheet_title = _as_text(raw_sheet.get("title")) or f"工作表 {index}"
        sheets.append(Sheet(name=sheet_title, root=root))

    if not sheets:
        raise XMindParseError("content.json 中没有有效的主题树。")
    return sheets, "XMind（content.json）"


def _topic_from_json(data: dict[str, Any]) -> Topic:
    title = _as_text(data.get("title")).strip()
    if not title:
        title = _PLACEHOLDER_TITLE

    children: list[Topic] = []
    raw_children = data.get("children")
    if isinstance(raw_children, dict):
        attached = raw_children.get("attached")
        if isinstance(attached, dict):
            attached = [attached]
        if isinstance(attached, list):
            for child in attached:
                if isinstance(child, dict):
                    children.append(_topic_from_json(child))
    elif isinstance(raw_children, list):
        for child in raw_children:
            if isinstance(child, dict):
                children.append(_topic_from_json(child))

    return Topic(title=title, children=children)


def _as_text(value: Any) -> str:
    """兼容纯文本及少量富文本结构。"""

    if value is None:
        return ""
    if isinstance(value, str):
        return _normalize_newlines(value)
    if isinstance(value, (int, float)):
        return str(value)
    if isinstance(value, dict):
        for key in ("text", "content", "title"):
            if key in value:
                return _as_text(value[key])
    if isinstance(value, Iterable) and not isinstance(value, (bytes, bytearray)):
        return "".join(_as_text(item) for item in value)
    return str(value)


# ---------------------------------------------------------------------------
# XMind 8 / 2013 (content.xml)
# ---------------------------------------------------------------------------


def _parse_content_xml(raw: bytes) -> tuple[list[Sheet], str]:
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as exc:
        raise XMindParseError("content.xml 格式无效。") from exc

    sheet_elements = [child for child in root.iter() if _local_name(child.tag) == "sheet"]
    sheets: list[Sheet] = []
    for index, sheet_element in enumerate(sheet_elements, start=1):
        root_topic = next(
            (
                child
                for child in list(sheet_element)
                if _local_name(child.tag) == "topic"
            ),
            None,
        )
        if root_topic is None:
            continue
        title = _xml_direct_text(sheet_element, "title") or f"工作表 {index}"
        sheets.append(Sheet(name=title, root=_topic_from_xml(root_topic)))

    if not sheets:
        raise XMindParseError("content.xml 中没有有效的主题树。")
    return sheets, "XMind 8（content.xml）"


def _topic_from_xml(element: ET.Element) -> Topic:
    title = _xml_direct_text(element, "title").strip()
    if not title:
        title = _PLACEHOLDER_TITLE

    children: list[Topic] = []
    for child_group in list(element):
        if _local_name(child_group.tag) != "children":
            continue
        for topics in list(child_group):
            if _local_name(topics.tag) != "topics":
                continue
            topic_type = (topics.get("type") or "attached").lower()
            if topic_type != "attached":
                continue
            for child in list(topics):
                if _local_name(child.tag) == "topic":
                    children.append(_topic_from_xml(child))

    return Topic(title=title, children=children)


def _xml_direct_text(element: ET.Element, tag_name: str) -> str:
    for child in list(element):
        if _local_name(child.tag) == tag_name:
            return _normalize_newlines("".join(child.itertext()))
    return ""


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


# ---------------------------------------------------------------------------
# 通用工具
# ---------------------------------------------------------------------------


def _normalize_newlines(value: str) -> str:
    return value.replace("\r\n", "\n").replace("\r", "\n")


def _short_error(exc: Exception) -> str:
    message = str(exc).strip().replace("\n", " ")
    if len(message) > 160:
        message = message[:157] + "..."
    return message or exc.__class__.__name__
