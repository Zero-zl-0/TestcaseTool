"""读取已生成的测试用例 Excel，并支持按子模块执行、回写执行情况。"""

from __future__ import annotations

import os
import tempfile
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .exporter import EXECUTION_OPTIONS

# 执行范围
SCOPE_ALL = "all"
SCOPE_P0 = "p0"
SCOPE_P0_P1 = "p0_p1"
SCOPE_LABELS = {
    SCOPE_ALL: "全量执行",
    SCOPE_P0: "执行 P0",
    SCOPE_P0_P1: "执行 P0 + P1",
}

# 热键对应的执行情况值（沿用执行情况字段的既有选项）
STATUS_PASS = "已通过"
STATUS_FAIL = "未通过"
STATUS_BLOCKED = "无法执行"
STATUS_SKIP = "无须测试"
HOTKEY_STATUSES = {
    "F1": STATUS_PASS,
    "F2": STATUS_FAIL,
    "F3": STATUS_BLOCKED,
    "F4": STATUS_SKIP,
}

_PRIORITY_HEADER = "用例优先级"
_EXECUTION_HEADER = "执行情况"


class ExecutionError(Exception):
    """可以直接展示给用户的执行错误。"""


@dataclass(slots=True)
class ExecutionCase:
    sheet_title: str
    row_index: int
    path: tuple[str, ...]
    priority: str
    status: str
    status_column: int
    group_size: int

    @property
    def case_name(self) -> str:
        """子模块以下的相对路径，避免深层用例丢失上级上下文。"""

        if not self.path:
            return ""
        relative = self.path[self.group_size :]
        return " / ".join(relative) if relative else self.path[-1]

    @property
    def prefix(self) -> tuple[str, ...]:
        return self.path[: self.group_size]

    @property
    def is_done(self) -> bool:
        return bool(self.status)

    @property
    def status_display(self) -> str:
        return self.status or "待执行"


@dataclass(slots=True)
class ExecutionGroup:
    sheet_title: str
    prefix: tuple[str, ...]
    cases: list[ExecutionCase] = field(default_factory=list)

    @property
    def label(self) -> str:
        values = [value for value in self.prefix if value]
        return " / ".join(values) if values else "全部用例"

    @property
    def short_label(self) -> str:
        values = [value for value in self.prefix if value]
        return values[-1] if values else "全部用例"

    @property
    def pending_cases(self) -> list[ExecutionCase]:
        return [case for case in self.cases if not case.is_done]

    @property
    def done_count(self) -> int:
        return sum(1 for case in self.cases if case.is_done)


class ExecutionSession:
    """一份可执行的 Excel 用例表及其在内存中的修改。"""

    def __init__(
        self,
        path: Path,
        workbook: Workbook,
        cases: list[ExecutionCase],
    ) -> None:
        self.path = path
        self.workbook = workbook
        self.cases = cases

    @property
    def sheet_count(self) -> int:
        return len({case.sheet_title for case in self.cases})

    def matching_cases(self, scope: str) -> list[ExecutionCase]:
        return [case for case in self.cases if _matches_scope(case.priority, scope)]

    def counts(self, scope: str) -> tuple[int, int]:
        """返回 (符合范围的用例总数, 其中尚未执行的条数)。"""

        matched = self.matching_cases(scope)
        pending = sum(1 for case in matched if not case.is_done)
        return len(matched), pending

    def groups_for_scope(self, scope: str) -> list[ExecutionGroup]:
        """按同一子模块（相同上级路径）分组，只保留还有待执行行的组。"""

        grouped: dict[tuple[str, tuple[str, ...]], list[ExecutionCase]] = {}
        order: list[tuple[str, tuple[str, ...]]] = []
        for case in self.matching_cases(scope):
            key = (case.sheet_title, case.prefix)
            if key not in grouped:
                grouped[key] = []
                order.append(key)
            grouped[key].append(case)

        groups: list[ExecutionGroup] = []
        for sheet_title, prefix in order:
            cases = grouped[(sheet_title, prefix)]
            if not any(not case.is_done for case in cases):
                continue
            groups.append(
                ExecutionGroup(
                    sheet_title=sheet_title,
                    prefix=prefix,
                    cases=cases,
                )
            )
        return groups

    def mark_case(self, case: ExecutionCase, status: str) -> None:
        if status not in EXECUTION_OPTIONS:
            raise ExecutionError(f"不支持的执行情况：{status}")
        worksheet = self.workbook[case.sheet_title]
        cell = worksheet.cell(row=case.row_index, column=case.status_column)
        cell.value = status
        cell.data_type = "s"
        case.status = status

    def status_counts(self, scope: str) -> dict[str, int]:
        counts = {status: 0 for status in EXECUTION_OPTIONS}
        counts["其他"] = 0
        for case in self.matching_cases(scope):
            if case.status in counts:
                counts[case.status] += 1
            elif case.status:
                counts["其他"] += 1
        return counts

    def save(self) -> None:
        _atomic_save_workbook(self.workbook, self.path)

    def close(self) -> None:
        try:
            self.workbook.close()
        except Exception:
            pass


def load_execution_session(path: str | Path) -> ExecutionSession:
    """读取包含「用例优先级 / 执行情况」两列的 Excel 用例表。"""

    source = Path(path)
    if not source.exists():
        raise ExecutionError(f"找不到 Excel 文件：{source}")
    if not source.is_file():
        raise ExecutionError(f"请选择一个 Excel 文件，而不是文件夹：{source}")

    try:
        workbook = load_workbook(source, data_only=False)
    except Exception as exc:
        raise ExecutionError(
            "无法读取该 Excel 文件。请确认文件未损坏，且不是正在被写入的状态。"
        ) from exc

    cases: list[ExecutionCase] = []
    try:
        for worksheet in workbook.worksheets:
            cases.extend(_read_sheet_cases(worksheet))
        if not cases:
            raise ExecutionError(
                "没有找到可执行的用例。\n\n"
                "请选择由本工具生成的用例 Excel，并确认表头中包含"
                f"「{_PRIORITY_HEADER}」和「{_EXECUTION_HEADER}」两列。"
            )
        _ensure_writable(source)
    except Exception:
        workbook.close()
        raise

    return ExecutionSession(path=source, workbook=workbook, cases=cases)


def _read_sheet_cases(worksheet: Worksheet) -> list[ExecutionCase]:
    header_cells = list(worksheet[1])
    headers = {
        cell.column: _display_text(cell.value)
        for cell in header_cells
        if cell.value is not None
    }
    priority_column = _find_column(headers, _PRIORITY_HEADER)
    status_column = _find_column(headers, _EXECUTION_HEADER)
    if priority_column is None or status_column is None:
        return []
    if priority_column <= 1 or status_column <= priority_column:
        return []

    hierarchy_columns = list(range(1, priority_column))
    submodule_level = _find_submodule_level(headers, hierarchy_columns)
    merged_values = _merged_values(worksheet)

    cases: list[ExecutionCase] = []
    for row_index in range(2, worksheet.max_row + 1):
        hierarchy: list[str] = []
        for column in hierarchy_columns:
            value = worksheet.cell(row=row_index, column=column).value
            if _is_blank(value):
                value = merged_values.get((row_index, column))
            hierarchy.append(_display_text(value))

        if not any(hierarchy):
            continue

        last_non_empty = -1
        for index, value in enumerate(hierarchy):
            if value:
                last_non_empty = index
        if last_non_empty < 0:
            continue

        priority = _display_text(
            worksheet.cell(row=row_index, column=priority_column).value
        ).upper()
        status = _display_text(
            worksheet.cell(row=row_index, column=status_column).value
        )
        path = tuple(hierarchy[: last_non_empty + 1])
        group_size = _group_size_for_path(path, submodule_level)
        cases.append(
            ExecutionCase(
                sheet_title=worksheet.title,
                row_index=row_index,
                path=path,
                priority=priority,
                status=status,
                status_column=status_column,
                group_size=group_size,
            )
        )
    return cases


def _find_column(headers: dict[int, str], target: str) -> int | None:
    for column, value in headers.items():
        if value == target:
            return column
    return None


def _find_submodule_level(
    headers: dict[int, str],
    hierarchy_columns: list[int],
) -> int | None:
    """在层级表头中定位「子模块」列；没有该列时返回 None。"""

    for column in hierarchy_columns:
        if "子模块" in headers.get(column, ""):
            return column
    return None


def _group_size_for_path(path: tuple[str, ...], submodule_level: int | None) -> int:
    if not path:
        return 0
    if submodule_level is not None:
        # 至少留出最后一层作为用例名；短路径则自动退到上一层
        return min(submodule_level, len(path) - 1)
    return len(path) - 1


def _merged_values(worksheet: Worksheet) -> dict[tuple[int, int], object]:
    values: dict[tuple[int, int], object] = {}
    for merged_range in worksheet.merged_cells.ranges:
        top_left = worksheet.cell(
            row=merged_range.min_row, column=merged_range.min_col
        ).value
        if top_left is None:
            continue
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for column in range(merged_range.min_col, merged_range.max_col + 1):
                if row == merged_range.min_row and column == merged_range.min_col:
                    continue
                values[(row, column)] = top_left
    return values


def _matches_scope(priority: str, scope: str) -> bool:
    if scope == SCOPE_ALL:
        return True
    if scope == SCOPE_P0:
        return priority == "P0"
    if scope == SCOPE_P0_P1:
        return priority in ("P0", "P1")
    raise ExecutionError(f"未知的执行范围：{scope}")


def _display_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    text = " ".join(part.strip() for part in text.split("\n"))
    return text.strip()


def _is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _ensure_writable(path: Path) -> None:
    try:
        with path.open("r+b"):
            pass
    except OSError as exc:
        raise ExecutionError(
            "该 Excel 文件正在被其他程序占用（通常是 Excel 已打开）。\n\n"
            "请先关闭 Excel，再重新开始执行。"
        ) from exc


def _atomic_save_workbook(workbook: Workbook, destination: Path) -> None:
    temp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb",
            prefix=".xmind2case_exec_",
            suffix=".xlsx",
            dir=destination.parent,
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
        workbook.save(temp_path)
        os.replace(temp_path, destination)
        temp_path = None
    except PermissionError as exc:
        raise ExecutionError(
            "保存执行结果失败：文件正在被 Excel 等程序占用。\n"
            "请关闭 Excel 后重试。"
        ) from exc
    except OSError as exc:
        raise ExecutionError(f"保存执行结果失败：{exc}") from exc
    finally:
        if temp_path is not None:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass


def available_scopes(session: ExecutionSession) -> list[tuple[str, str, int, int]]:
    """返回所有范围及其 (总数, 待执行数)，供选择窗口展示。"""

    result: list[tuple[str, str, int, int]] = []
    for scope, label in SCOPE_LABELS.items():
        total, pending = session.counts(scope)
        result.append((scope, label, total, pending))
    return result
