from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import load_workbook

from xmind2case.execution import (
    SCOPE_ALL,
    SCOPE_P0,
    SCOPE_P0_P1,
    ExecutionError,
    load_execution_session,
)
from xmind2case.exporter import export_to_excel
from xmind2case.parser import parse_xmind
from tests.conftest import (
    json_root,
    json_sheet,
    json_topic,
    make_json_xmind,
)


def _make_executable(tmp_path: Path, priorities: list[str | None] | None = None) -> Path:
    sheet = json_sheet(
        "登录测试",
        json_root(
            "登录模块",
            [
                json_topic(
                    "account",
                    "账号密码登录",
                    [
                        json_topic("case1", "正确账号密码"),
                        json_topic("case2", "密码错误"),
                        json_topic("case3", "账号为空"),
                    ],
                ),
                json_topic(
                    "sms",
                    "短信验证码登录",
                    [
                        json_topic("case4", "验证码正确"),
                        json_topic("case5", "验证码错误"),
                        json_topic("case6", "验证码过期"),
                    ],
                ),
                json_topic(
                    "safety",
                    "登录安全",
                    [json_topic("case7", "连续错误后锁定")],
                ),
            ],
        ),
    )
    source = make_json_xmind(tmp_path / "login.xmind", [sheet])
    workbook = parse_xmind(source)
    output = tmp_path / "login.xlsx"
    export_to_excel(workbook, ["模块", "子模块", "测试点"], output)

    if priorities is not None:
        excel = load_workbook(output)
        worksheet = excel.active
        for row_index, priority in enumerate(priorities, start=2):
            if priority is not None:
                worksheet.cell(row=row_index, column=4, value=priority)
        excel.save(output)
    return output


def test_load_groups_and_priority_counts(tmp_path: Path) -> None:
    output = _make_executable(
        tmp_path,
        ["P0", "P1", "P2", "P0", "P0", "P3", "P1"],
    )
    session = load_execution_session(output)
    try:
        assert len(session.cases) == 7
        assert session.sheet_count == 1
        assert session.cases[0].prefix == ("登录模块", "账号密码登录")
        assert session.cases[0].case_name == "正确账号密码"
        assert session.cases[0].priority == "P0"
        assert session.cases[0].status == ""

        assert session.counts(SCOPE_ALL) == (7, 7)
        assert session.counts(SCOPE_P0) == (3, 3)
        assert session.counts(SCOPE_P0_P1) == (5, 5)

        all_groups = session.groups_for_scope(SCOPE_ALL)
        assert [group.short_label for group in all_groups] == [
            "账号密码登录",
            "短信验证码登录",
            "登录安全",
        ]
        assert [len(group.cases) for group in all_groups] == [3, 3, 1]
        assert [len(group.pending_cases) for group in all_groups] == [3, 3, 1]

        p0_groups = session.groups_for_scope(SCOPE_P0)
        assert [group.short_label for group in p0_groups] == [
            "账号密码登录",
            "短信验证码登录",
        ]
        assert [len(group.pending_cases) for group in p0_groups] == [1, 2]
    finally:
        session.close()


def test_existing_status_is_skipped_and_counted(tmp_path: Path) -> None:
    output = _make_executable(
        tmp_path,
        ["P0", "P1", "P2", "P0", "P0", "P3", "P1"],
    )
    excel = load_workbook(output)
    worksheet = excel.active
    worksheet["E2"] = "已通过"
    worksheet["E5"] = "无法执行"
    excel.save(output)

    session = load_execution_session(output)
    try:
        assert session.cases[0].is_done
        assert session.cases[3].is_done
        assert session.counts(SCOPE_ALL) == (7, 5)
        groups = session.groups_for_scope(SCOPE_ALL)
        assert len(groups) == 3
        account_group = groups[0]
        assert account_group.done_count == 1
        assert [case.case_name for case in account_group.pending_cases] == [
            "密码错误",
            "账号为空",
        ]
        assert len(groups[1].pending_cases) == 2
        assert groups[2].short_label == "登录安全"
    finally:
        session.close()


def test_mark_and_save_updates_excel_and_keeps_validation(tmp_path: Path) -> None:
    output = _make_executable(
        tmp_path,
        ["P0", "P1", "P2", "P0", "P0", "P3", "P1"],
    )
    session = load_execution_session(output)
    try:
        group = session.groups_for_scope(SCOPE_ALL)[0]
        first, second, _third = group.cases
        session.mark_case(first, "已通过")
        session.mark_case(second, "未通过")
        session.save()
        assert first.status == "已通过"
        assert second.status == "未通过"
    finally:
        session.close()

    excel = load_workbook(output)
    worksheet = excel.active
    assert worksheet["E2"].value == "已通过"
    assert worksheet["E3"].value == "未通过"
    assert worksheet["E4"].value is None
    assert sorted(str(r) for r in worksheet.merged_cells.ranges) == [
        "A2:A8",
        "B2:B4",
        "B5:B7",
    ]
    assert len(worksheet.data_validations.dataValidation) == 2

    # 重新加载后可以继续执行
    session2 = load_execution_session(output)
    try:
        assert session2.cases[0].status == "已通过"
        assert session2.cases[1].status == "未通过"
        assert session2.counts(SCOPE_ALL) == (7, 5)
        assert session2.groups_for_scope(SCOPE_ALL)[0].short_label == "账号密码登录"
    finally:
        session2.close()


def test_blank_priority_only_runs_in_full_scope(tmp_path: Path) -> None:
    output = _make_executable(tmp_path)
    session = load_execution_session(output)
    try:
        assert session.counts(SCOPE_ALL) == (7, 7)
        assert session.counts(SCOPE_P0) == (0, 0)
        assert session.counts(SCOPE_P0_P1) == (0, 0)
        groups = session.groups_for_scope(SCOPE_ALL)
        assert len(groups) == 3
        assert session.groups_for_scope(SCOPE_P0) == []
    finally:
        session.close()


def test_multiple_sheets_are_loaded_as_separate_groups(tmp_path: Path) -> None:
    sheets = [
        json_sheet(
            "画布一",
            json_root("模块一", [json_topic("a", "子模块一", [json_topic("a1", "用例一")])]),
            "s1",
        ),
        json_sheet(
            "画布二",
            json_root("模块二", [json_topic("b", "子模块二", [json_topic("b1", "用例二")])]),
            "s2",
        ),
    ]
    source = make_json_xmind(tmp_path / "multi.xmind", sheets)
    output = tmp_path / "multi.xlsx"
    export_to_excel(parse_xmind(source), ["模块", "子模块", "用例"], output)
    session = load_execution_session(output)
    try:
        assert len(session.cases) == 2
        assert session.sheet_count == 2
        groups = session.groups_for_scope(SCOPE_ALL)
        assert [(group.sheet_title, group.short_label) for group in groups] == [
            ("画布一", "子模块一"),
            ("画布二", "子模块二"),
        ]
    finally:
        session.close()


def test_invalid_workbook_errors(tmp_path: Path) -> None:
    empty = tmp_path / "bad.xlsx"
    from openpyxl import Workbook

    workbook = Workbook()
    workbook.active["A1"] = "不是用例表"
    workbook.save(empty)
    with pytest.raises(ExecutionError, match="没有找到"):
        load_execution_session(empty)

    with pytest.raises(ExecutionError, match="找不到"):
        load_execution_session(tmp_path / "missing.xlsx")

    broken = tmp_path / "broken.xlsx"
    broken.write_text("not an excel file", encoding="utf-8")
    with pytest.raises(ExecutionError, match="无法读取"):
        load_execution_session(broken)


def test_submodule_grouping_flattens_deeper_levels(tmp_path: Path) -> None:
    sheet = json_sheet(
        "深层分组",
        json_root(
            "模块",
            [
                json_topic(
                    "fire",
                    "开火",
                    [
                        json_topic(
                            "bullet",
                            "子弹",
                            [
                                json_topic("hit", "命中"),
                                json_topic("reduce", "减少"),
                            ],
                        ),
                        json_topic("flame", "火焰"),
                    ],
                )
            ],
        ),
    )
    source = make_json_xmind(tmp_path / "deep_group.xmind", [sheet])
    output = tmp_path / "deep_group.xlsx"
    export_to_excel(
        parse_xmind(source),
        ["模块", "子模块", "测试点", "测试项"],
        output,
    )
    session = load_execution_session(output)
    try:
        assert len(session.cases) == 3
        groups = session.groups_for_scope(SCOPE_ALL)
        assert len(groups) == 1
        group = groups[0]
        assert group.label == "模块 / 开火"
        assert [case.case_name for case in group.cases] == [
            "子弹 / 命中",
            "子弹 / 减少",
            "火焰",
        ]
    finally:
        session.close()


def test_no_submodule_header_falls_back_to_immediate_parent(tmp_path: Path) -> None:
    sheet = json_sheet(
        "无子模块表头",
        json_root(
            "模块",
            [
                json_topic(
                    "fire",
                    "开火",
                    [
                        json_topic(
                            "bullet",
                            "子弹",
                            [
                                json_topic("hit", "命中"),
                                json_topic("reduce", "减少"),
                            ],
                        ),
                        json_topic("flame", "火焰"),
                    ],
                )
            ],
        ),
    )
    source = make_json_xmind(tmp_path / "no_submodule.xmind", [sheet])
    output = tmp_path / "no_submodule.xlsx"
    export_to_excel(
        parse_xmind(source),
        ["模块", "功能", "测试点", "测试项"],
        output,
    )
    session = load_execution_session(output)
    try:
        groups = session.groups_for_scope(SCOPE_ALL)
        assert [(group.short_label, len(group.cases)) for group in groups] == [
            ("子弹", 2),
            ("开火", 1),
        ]
        assert groups[0].cases[0].case_name == "命中"
    finally:
        session.close()


def test_unknown_status_is_treated_as_done(tmp_path: Path) -> None:
    output = _make_executable(tmp_path)
    excel = load_workbook(output)
    excel.active["E2"] = "历史导入状态"
    excel.save(output)
    session = load_execution_session(output)
    try:
        assert session.cases[0].is_done
        assert session.counts(SCOPE_ALL) == (7, 6)
        status_counts = session.status_counts(SCOPE_ALL)
        assert status_counts["其他"] == 1
    finally:
        session.close()
