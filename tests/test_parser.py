from __future__ import annotations

import json
import zipfile
from pathlib import Path

import pytest

from xmind2case.models import XMindParseError
from xmind2case.parser import parse_xmind
from tests.conftest import (
    json_root,
    json_sheet,
    json_topic,
    make_json_xmind,
    make_xml_xmind,
)


def test_parse_content_json(tmp_path: Path, simple_sheet: dict) -> None:
    path = make_json_xmind(tmp_path / "demo.xmind", [simple_sheet])
    workbook = parse_xmind(path)

    assert "content.json" in workbook.source_format
    assert len(workbook.sheets) == 1
    sheet = workbook.sheets[0]
    assert sheet.name == "登录测试"
    assert sheet.root.title == "A"
    assert [child.title for child in sheet.root.children] == ["B"]
    assert [child.title for child in sheet.root.children[0].children] == ["C", "D"]


def test_parse_multiple_sheets_and_placeholder_title(tmp_path: Path) -> None:
    sheets = [
        json_sheet("第一页", json_root("根主题"), "s1"),
        json_sheet(
            "第二页",
            json_root(
                "",
                [
                    json_topic("x", "   "),
                ],
            ),
            "s2",
        ),
    ]
    workbook = parse_xmind(make_json_xmind(tmp_path / "multi.xmind", sheets))
    assert [sheet.name for sheet in workbook.sheets] == ["第一页", "第二页"]
    assert workbook.sheets[1].root.title == "（未命名）"
    assert workbook.sheets[1].root.children[0].title == "（未命名）"


def test_parse_xmind8_xml(tmp_path: Path) -> None:
    content_xml = """<?xml version="1.0" encoding="UTF-8" standalone="no"?>
<xmap-content xmlns="urn:xmind:xmap:xmlns:content:2.0" version="2.0">
  <sheet id="sheet-1">
    <title>旧版画布</title>
    <topic id="root">
      <title>登录模块</title>
      <children>
        <topics type="attached">
          <topic id="child">
            <title>正常登录</title>
            <children>
              <topics type="attached">
                <topic id="leaf-1"><title>账号密码正确</title></topic>
                <topic id="leaf-2"><title>验证码正确</title></topic>
              </topics>
              <topics type="detached">
                <topic id="floating"><title>独立主题</title></topic>
              </topics>
            </children>
          </topic>
        </topics>
      </children>
    </topic>
  </sheet>
</xmap-content>
"""
    workbook = parse_xmind(make_xml_xmind(tmp_path / "legacy.xmind", content_xml))
    sheet = workbook.sheets[0]
    assert sheet.name == "旧版画布"
    assert sheet.root.title == "登录模块"
    assert [child.title for child in sheet.root.children] == ["正常登录"]
    assert [child.title for child in sheet.root.children[0].children] == [
        "账号密码正确",
        "验证码正确",
    ]


def test_json_falls_back_to_xml_when_broken(tmp_path: Path) -> None:
    content_xml = """<xmap-content xmlns="urn:xmind:xmap:xmlns:content:2.0">
      <sheet><title>XML 画布</title><topic><title>备用主题</title></topic></sheet>
    </xmap-content>"""
    path = tmp_path / "both.xmind"
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("content.json", "{not valid json")
        archive.writestr("content.xml", content_xml)

    workbook = parse_xmind(path)
    assert workbook.sheets[0].name == "XML 画布"
    assert "XML" in workbook.source_format or "content.xml" in workbook.source_format


def test_json_preferred_when_both_valid(tmp_path: Path, simple_sheet: dict) -> None:
    xml = """<xmap-content xmlns="urn:xmind:xmap:xmlns:content:2.0">
      <sheet><title>XML</title><topic><title>XML 主题</title></topic></sheet>
    </xmap-content>"""
    path = tmp_path / "both.xmind"
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("content.json", json.dumps([simple_sheet], ensure_ascii=False))
        archive.writestr("content.xml", xml)
    workbook = parse_xmind(path)
    assert workbook.sheets[0].name == "登录测试"


def test_invalid_and_incomplete_files(tmp_path: Path) -> None:
    not_zip = tmp_path / "broken.xmind"
    not_zip.write_text("hello", encoding="utf-8")
    with pytest.raises(XMindParseError, match="无法打开"):
        parse_xmind(not_zip)

    no_content = tmp_path / "empty.xmind"
    with zipfile.ZipFile(no_content, "w") as archive:
        archive.writestr("metadata.json", "{}")
    with pytest.raises(XMindParseError, match="content.json"):
        parse_xmind(no_content)

    with pytest.raises(XMindParseError, match="找不到文件"):
        parse_xmind(tmp_path / "missing.xmind")

    folder = tmp_path / "folder.xmind"
    folder.mkdir()
    with pytest.raises(XMindParseError, match="文件夹"):
        parse_xmind(folder)


def test_empty_sheet_list_is_error(tmp_path: Path) -> None:
    path = make_json_xmind(tmp_path / "empty_sheets.xmind", [])
    with pytest.raises(XMindParseError, match="没有"):
        parse_xmind(path)


def test_json_flexible_children_list(tmp_path: Path) -> None:
    content = [
        {
            "title": "画布",
            "rootTopic": {
                "title": "根",
                "children": [{"title": "子主题"}],
            },
        }
    ]
    path = make_json_xmind(tmp_path / "list_children.xmind", content)
    workbook = parse_xmind(path)
    assert workbook.sheets[0].root.children[0].title == "子主题"


def test_root_without_children_is_valid(tmp_path: Path) -> None:
    path = make_json_xmind(
        tmp_path / "single.xmind",
        [json_sheet("单主题", json_root("唯一主题"))],
    )
    workbook = parse_xmind(path)
    assert workbook.sheets[0].root.children == []
