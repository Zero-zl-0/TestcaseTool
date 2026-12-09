from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any

import pytest


def make_json_xmind(path: Path, sheets: list[dict[str, Any]]) -> Path:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(
            "content.json",
            json.dumps(sheets, ensure_ascii=False, indent=2),
        )
        archive.writestr("metadata.json", json.dumps({"activeSheetId": "s1"}))
    return path


def make_xml_xmind(path: Path, content_xml: str) -> Path:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("content.xml", content_xml)
    return path


def json_root(title: str, children: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    root: dict[str, Any] = {"id": "root", "title": title}
    if children is not None:
        root["children"] = {"attached": children}
    return root


def json_topic(
    topic_id: str,
    title: str,
    children: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    topic: dict[str, Any] = {"id": topic_id, "title": title}
    if children is not None:
        topic["children"] = {"attached": children}
    return topic


def json_sheet(title: str, root: dict[str, Any], sheet_id: str = "s1") -> dict[str, Any]:
    return {"id": sheet_id, "title": title, "rootTopic": root}


@pytest.fixture
def simple_sheet() -> dict[str, Any]:
    return json_sheet(
        "登录测试",
        json_root(
            "A",
            [
                json_topic(
                    "b",
                    "B",
                    [
                        json_topic("c", "C"),
                        json_topic("d", "D"),
                    ],
                )
            ],
        ),
    )
