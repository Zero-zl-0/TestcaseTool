from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from xmind2case.exporter import (
    default_headers,
    export_to_excel,
    flatten_sheet,
    normalize_headers,
)
from xmind2case.models import ExportError
from xmind2case.parser import parse_xmind
from tests.conftest import (
    json_root,
    json_sheet,
    json_topic,
    make_json_xmind,
)


def _merged(worksheet) -> set[str]:
    return {str(cell_range) for cell_range in worksheet.merged_cells.ranges}


def test_two_rows_and_merged_ancestors(tmp_path: Path, simple_sheet: dict) -> None:
    source = make_json_xmind(tmp_path / "demo.xmind", [simple_sheet])
    workbook = parse_xmind(source)
    output = tmp_path / "out.xlsx"
    summary = export_to_excel(workbook, ["模块", "子模块", "测试点"], output)

    assert summary.case_count == 2
    assert summary.sheet_count == 1
    assert summary.merged_range_count == 2
    assert output.exists()

    excel = load_workbook(output)
    worksheet = excel.active
    assert [worksheet.cell(1, column).value for column in range(1, 4)] == [
        "模块",
        "子模块",
        "测试点",
    ]
    assert worksheet["A2"].value == "A"
    assert worksheet["B2"].value == "B"
    assert worksheet["C2"].value == "C"
    assert worksheet["C3"].value == "D"
    assert worksheet["D1"].value == "用例优先级"
    assert worksheet["E1"].value == "执行情况"
    assert worksheet["D2"].value is None
    assert worksheet["D3"].value is None
    assert worksheet["E2"].value is None
    assert worksheet["E3"].value is None
    assert _merged(worksheet) == {"A2:A3", "B2:B3"}
    assert worksheet.freeze_panes == "A2"
    assert worksheet.sheet_view.showGridLines is False


def test_extra_fields_have_blank_cells_and_dropdown_validation(tmp_path: Path) -> None:
    sheet = json_sheet(
        "额外字段",
        json_root(
            "模块",
            [
                json_topic("a", "用例1"),
                json_topic("b", "用例2"),
            ],
        ),
    )
    workbook = parse_xmind(make_json_xmind(tmp_path / "extra.xmind", [sheet]))
    output = tmp_path / "extra.xlsx"
    export_to_excel(workbook, ["模块", "测试点"], output)
    worksheet = load_workbook(output).active

    assert worksheet.max_column == 4
    assert [worksheet.cell(1, column).value for column in range(1, 5)] == [
        "模块",
        "测试点",
        "用例优先级",
        "执行情况",
    ]
    for row in range(2, 4):
        assert worksheet.cell(row, 3).value is None
        assert worksheet.cell(row, 4).value is None
    assert _merged(worksheet) == {"A2:A3"}

    validations = list(worksheet.data_validations.dataValidation)
    assert len(validations) == 2
    by_range = {str(validation.sqref): validation for validation in validations}

    priority = by_range["C2:C3"]
    assert priority.type == "list"
    assert priority.allow_blank is True
    assert priority.showDropDown is False
    assert priority.formula1.strip('"') == "P0,P1,P2,P3"
    assert priority.showErrorMessage is True

    execution = by_range["D2:D3"]
    assert execution.type == "list"
    assert execution.allow_blank is True
    assert execution.formula1.strip('"') == "已通过,未通过,无法执行,无须测试"


def test_extra_fields_position_follows_hierarchy_depth(tmp_path: Path) -> None:
    sheet = json_sheet(
        "深一层",
        json_root(
            "A",
            [json_topic("b", "B", [json_topic("c", "C", [json_topic("d", "D")])])],
        ),
    )
    workbook = parse_xmind(make_json_xmind(tmp_path / "deep.xmind", [sheet]))
    output = tmp_path / "deep.xlsx"
    export_to_excel(workbook, ["L1", "L2", "L3", "L4"], output)
    worksheet = load_workbook(output).active

    # 4 层层级 + 2 个固定字段
    assert worksheet.max_column == 6
    assert worksheet["E1"].value == "用例优先级"
    assert worksheet["F1"].value == "执行情况"
    ranges = {str(validation.sqref) for validation in worksheet.data_validations.dataValidation}
    assert ranges == {"E2", "F2"}


def test_duplicate_leaf_names_are_not_merged_across_branches(tmp_path: Path) -> None:
    sheet = json_sheet(
        "重复文本",
        json_root(
            "项目",
            [
                json_topic(
                    "b1",
                    "分支一",
                    [json_topic("x1", "相同标题"), json_topic("y1", "另一个")],
                ),
                json_topic(
                    "b2",
                    "分支二",
                    [json_topic("x2", "相同标题"), json_topic("y2", "另一个")],
                ),
            ],
        ),
    )
    workbook = parse_xmind(make_json_xmind(tmp_path / "dupe.xmind", [sheet]))
    output = tmp_path / "dupe.xlsx"
    export_to_excel(workbook, ["一级", "二级", "三级"], output)
    worksheet = load_workbook(output).active

    # 第三列的文本虽然相同，但来自不同 XMind 节点，因此不能合并。
    assert _merged(worksheet) == {"A2:A5", "B2:B3", "B4:B5"}
    assert [worksheet.cell(row, 3).value for row in range(2, 6)] == [
        "相同标题",
        "另一个",
        "相同标题",
        "另一个",
    ]


def test_ragged_depths_and_blank_cells(tmp_path: Path) -> None:
    sheet = json_sheet(
        "长短路径",
        json_root(
            "根",
            [
                json_topic("short", "短路径"),
                json_topic("long", "长路径", [json_topic("deep", "更深一层")]),
            ],
        ),
    )
    workbook = parse_xmind(make_json_xmind(tmp_path / "ragged.xmind", [sheet]))
    output = tmp_path / "ragged.xlsx"
    summary = export_to_excel(workbook, ["一级", "二级", "三级"], output)
    worksheet = load_workbook(output).active

    assert summary.case_count == 2
    assert worksheet["A2"].value == "根"
    assert worksheet["B2"].value == "短路径"
    assert worksheet["C2"].value is None
    assert worksheet["B3"].value == "长路径"
    assert worksheet["C3"].value == "更深一层"
    assert _merged(worksheet) == {"A2:A3"}
    assert summary.merged_range_count == 1


def test_custom_headers_and_empty_fallback(tmp_path: Path, simple_sheet: dict) -> None:
    workbook = parse_xmind(make_json_xmind(tmp_path / "headers.xmind", [simple_sheet]))
    output = tmp_path / "headers.xlsx"
    export_to_excel(workbook, ["业务模块", " ", ""], output)
    worksheet = load_workbook(output).active

    assert worksheet["A1"].value == "业务模块"
    assert worksheet["B1"].value == "子模块"
    assert worksheet["C1"].value == "测试点"


def test_multiple_sheets_names_and_depths(tmp_path: Path) -> None:
    sheets = [
        json_sheet(
            "登录/模块",
            json_root("登录", [json_topic("child", "密码登录")]),
            "s1",
        ),
        json_sheet(
            "登录/模块",
            json_root(
                "订单",
                [
                    json_topic(
                        "order",
                        "下单",
                        [json_topic("pay", "支付", [json_topic("done", "完成")])],
                    )
                ],
            ),
            "s2",
        ),
    ]
    workbook = parse_xmind(make_json_xmind(tmp_path / "multi.xmind", sheets))
    output = tmp_path / "multi.xlsx"
    summary = export_to_excel(
        workbook,
        ["模块", "场景", "步骤", "结果"],
        output,
    )

    excel = load_workbook(output)
    assert summary.sheet_count == 2
    assert summary.case_count == 2
    assert excel.sheetnames == ["登录_模块", "登录_模块 (2)"]
    first = excel["登录_模块"]
    second = excel["登录_模块 (2)"]
    assert first.max_column == 4
    assert second.max_column == 6
    assert second["C2"].value == "支付"
    assert second["D2"].value == "完成"
    assert second["E1"].value == "用例优先级"
    assert second["F1"].value == "执行情况"
    first_ranges = {str(dv.sqref) for dv in first.data_validations.dataValidation}
    second_ranges = {str(dv.sqref) for dv in second.data_validations.dataValidation}
    assert first_ranges == {"C2", "D2"}
    assert second_ranges == {"E2", "F2"}


def test_headers_are_trimmed_to_sheet_depth(tmp_path: Path) -> None:
    sheet = json_sheet("浅层", json_root("A", [json_topic("b", "B")]))
    workbook = parse_xmind(make_json_xmind(tmp_path / "shallow.xmind", [sheet]))
    output = tmp_path / "shallow.xlsx"
    export_to_excel(workbook, ["L1", "L2", "L3", "L4"], output)
    worksheet = load_workbook(output).active
    assert worksheet.max_column == 4
    assert [worksheet.cell(1, c).value for c in range(1, 5)] == [
        "L1",
        "L2",
        "用例优先级",
        "执行情况",
    ]


def test_formula_like_and_illegal_characters_become_text(tmp_path: Path) -> None:
    sheet = json_sheet(
        "特殊字符",
        json_root(
            "=SUM(1,2)",
            [
                json_topic("bad", "#REF!"),
                json_topic("ctrl", "含控制字符\x01的值"),
                json_topic("newline", "第一行\n第二行"),
            ],
        ),
    )
    workbook = parse_xmind(make_json_xmind(tmp_path / "special.xmind", [sheet]))
    output = tmp_path / "special.xlsx"
    export_to_excel(workbook, ["=1+1", "@标题", ""], output)
    worksheet = load_workbook(output).active

    assert worksheet["A1"].value == "=1+1"
    assert worksheet["A1"].data_type == "s"
    assert worksheet["A2"].value == "=SUM(1,2)"
    assert worksheet["A2"].data_type == "s"
    assert worksheet["B2"].value == "#REF!"
    assert worksheet["B2"].data_type == "s"
    assert worksheet["B3"].value == "含控制字符的值"
    assert worksheet["B4"].value == "第一行\n第二行"
    # 确保生成的文件里没有任何公式节点
    with zipfile.ZipFile(output) as archive:
        sheet_xml = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert "<f>" not in sheet_xml


def test_output_suffix_is_normalized_and_file_overwritten(tmp_path: Path) -> None:
    sheet = json_sheet("  ", json_root("A"))
    workbook = parse_xmind(make_json_xmind(tmp_path / "one.xmind", [sheet]))
    output = tmp_path / "result.xls"
    summary = export_to_excel(workbook, [], output)
    assert summary.output_path == tmp_path / "result.xlsx"

    # 再次导出不能因为文件已存在而失败
    summary2 = export_to_excel(workbook, [], summary.output_path)
    assert summary2.output_path == summary.output_path
    assert load_workbook(summary2.output_path).active["A1"].value == "模块"


def test_empty_workbook_raises(tmp_path: Path) -> None:
    from xmind2case.models import ParsedWorkbook

    workbook = ParsedWorkbook(source_path=tmp_path / "x.xmind", sheets=[], source_format="test")
    with pytest.raises(ExportError, match="没有找到"):
        export_to_excel(workbook, ["A"], tmp_path / "out.xlsx")


def test_sheet_name_sanitization(tmp_path: Path) -> None:
    sheets = [
        json_sheet("bad[]:*?/\\name", json_root("A"), "s1"),
        json_sheet("History", json_root("B"), "s2"),
        json_sheet("x" * 40, json_root("C"), "s3"),
    ]
    workbook = parse_xmind(make_json_xmind(tmp_path / "names.xmind", sheets))
    output = tmp_path / "names.xlsx"
    export_to_excel(workbook, ["层级1"], output)
    names = load_workbook(output).sheetnames
    assert names[0] == "bad_______name"
    assert names[1] == "History_"
    assert len(names[2]) == 31


def test_flatten_uses_leaf_only_and_preserves_order(tmp_path: Path) -> None:
    sheet = json_sheet(
        "顺序",
        json_root(
            "根",
            [
                json_topic("a", "第一个", [json_topic("a1", "1-1"), json_topic("a2", "1-2")]),
                json_topic("b", "第二个"),
            ],
        ),
    )
    workbook = parse_xmind(make_json_xmind(tmp_path / "order.xmind", [sheet]))
    paths = flatten_sheet(workbook.sheets[0])
    assert [[topic.title for topic in path] for path in paths] == [
        ["根", "第一个", "1-1"],
        ["根", "第一个", "1-2"],
        ["根", "第二个"],
    ]


def test_default_and_normalize_headers() -> None:
    assert default_headers(3) == ["模块", "子模块", "测试点"]
    assert default_headers(6)[-1] == "层级 6"
    assert normalize_headers(["", "自定义"], 3) == ["模块", "自定义", "测试点"]
    with pytest.raises(ExportError):
        normalize_headers([], 16_385)
