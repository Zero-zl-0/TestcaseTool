"""生成演示用的 XMind 文件与对应 Excel 示例。"""

from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
sys.path.insert(0, str(ROOT))

from xmind2case.exporter import export_to_excel  # noqa: E402
from xmind2case.parser import parse_xmind  # noqa: E402


def topic(topic_id: str, title: str, children: list[dict] | None = None) -> dict:
    data = {"id": topic_id, "class": "topic", "title": title}
    if children:
        data["children"] = {"attached": children}
    return data


def build_content() -> list[dict]:
    return [
        {
            "id": "sheet-login",
            "class": "sheet",
            "title": "登录模块",
            "rootTopic": topic(
                "root-login",
                "登录模块",
                [
                    topic(
                        "account-login",
                        "账号密码登录",
                        [
                            topic("case-1", "输入正确的用户名和密码"),
                            topic("case-2", "密码错误"),
                            topic("case-3", "用户名为空"),
                        ],
                    ),
                    topic(
                        "sms-login",
                        "短信验证码登录",
                        [
                            topic("case-4", "验证码正确"),
                            topic("case-5", "验证码错误"),
                            topic("case-6", "验证码已过期"),
                        ],
                    ),
                    topic(
                        "login-safety",
                        "登录安全",
                        [
                            topic("case-7", "连续输错密码后的账号锁定"),
                        ],
                    ),
                ],
            ),
        }
    ]


def main() -> None:
    SAMPLES.mkdir(exist_ok=True)
    xmind_path = SAMPLES / "示例-登录模块.xmind"
    content = build_content()
    metadata = {
        "creator": {"name": "XMind", "version": "12.0.2"},
        "activeSheetId": "sheet-login",
    }
    manifest = {
        "file-entries": {
            "content.json": {},
            "metadata.json": {},
        }
    }
    with zipfile.ZipFile(xmind_path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(
            "content.json",
            json.dumps(content, ensure_ascii=False, indent=2),
        )
        archive.writestr(
            "metadata.json",
            json.dumps(metadata, ensure_ascii=False, indent=2),
        )
        archive.writestr(
            "manifest.json",
            json.dumps(manifest, ensure_ascii=False, indent=2),
        )

    workbook = parse_xmind(xmind_path)
    output = SAMPLES / "示例-登录模块_测试用例.xlsx"
    summary = export_to_excel(
        workbook,
        ["模块", "子模块", "测试点"],
        output,
    )
    print(f"已生成：{xmind_path}")
    print(
        f"已生成：{output}（{summary.case_count} 条用例，"
        f"{summary.merged_range_count} 处合并）"
    )


if __name__ == "__main__":
    main()
