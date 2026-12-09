"""把解析后的 XMind 主题树转换为带合并单元格的 Excel 测试用例。"""

from __future__ import annotations

import math
import os
import re
import tempfile
import unicodedata
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

from .models import (
    ConversionSummary,
    ExportError,
    ParsedWorkbook,
    Sheet,
    Topic,
)

# 数据行从第 2 行开始（第 1 行是表头）
_FIRST_DATA_ROW = 2
_EXCEL_MAX_ROWS = 1_048_576
_EXCEL_MAX_COLUMNS = 16_384
_EXCEL_MAX_CELL_CHARS = 32_767

_DEFAULT_HEADER_NAMES = ("模块", "子模块", "测试点", "测试项", "测试场景")

# 层级列之后固定追加的两个用例字段（不参与层级合并）
EXTRA_HEADERS = ("用例优先级", "执行情况")
PRIORITY_OPTIONS = ("P0", "P1", "P2", "P3")
EXECUTION_OPTIONS = ("已通过", "未通过", "无法执行", "无须测试")
_EXTRA_FIELD_COUNT = len(EXTRA_HEADERS)
_EXTRA_FIELD_WIDTH = 15.0

_HEADER_FILL = PatternFill("solid", fgColor="173B5E")
_HEADER_FONT = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
_HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=True)
_BODY_FONT = Font(name="Microsoft YaHei", size=10.5, color="26344A")
_BODY_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=True)

_THIN_SIDE = Side(style="thin", color="C9D5E4")
_MEDIUM_SIDE = Side(style="medium", color="8FA8C8")
_BODY_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_HEADER_BORDER = Border(
    left=_THIN_SIDE,
    right=_THIN_SIDE,
    top=_THIN_SIDE,
    bottom=Side(style="medium", color="0F2A45"),
)

_ILLEGAL_XML_CHARS = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]")
_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")
_CONTROL_CHARS = re.compile(r"[\x00-\x1F\x7F]")


def default_header_name(index: int) -> str:
    """返回第 ``index``（从 0 开始）层的默认表头。"""

    if index < len(_DEFAULT_HEADER_NAMES):
        return _DEFAULT_HEADER_NAMES[index]
    return f"层级 {index + 1}"


def default_headers(count: int) -> list[str]:
    return [default_header_name(index) for index in range(max(0, count))]


def normalize_headers(headers: Sequence[str], depth: int) -> list[str]:
    """补齐并清理表头名称，确保每一层都有非空标题。"""

    if depth > _EXCEL_MAX_COLUMNS:
        raise ExportError(f"主题层级过深（{depth} 层），超出了 Excel 的列数限制。")

    result: list[str] = []
    for index in range(depth):
        raw = headers[index] if index < len(headers) else ""
        name = _clean_text(raw).strip()
        result.append(name or default_header_name(index))
    return result


def flatten_sheet(sheet: Sheet) -> list[tuple[Topic, ...]]:
    """把画布展开成一条条从根到叶子的路径。

    每个叶子节点对应 Excel 中的一条用例；路径上节点的先后顺序就是列顺序。
    """

    rows: list[tuple[Topic, ...]] = []

    def walk(topic: Topic, path: tuple[Topic, ...]) -> None:
        current = path + (topic,)
        if topic.children:
            for child in topic.children:
                walk(child, current)
        else:
            rows.append(current)

    walk(sheet.root, ())
    return rows


def workbook_depth(workbook: ParsedWorkbook) -> int:
    """整个 XMind 文件的最大主题层级。"""

    depth = 0
    for sheet in workbook.sheets:
        depth = max(depth, max((len(row) for row in flatten_sheet(sheet)), default=0))
    return depth


def export_to_excel(
    workbook: ParsedWorkbook,
    headers: Sequence[str],
    output_path: str | Path,
) -> ConversionSummary:
    """生成 Excel 文件。

    * 每个叶子节点生成一行；
    * 同一父节点下的连续叶子，其共同上级单元格会纵向合并；
    * 是否合并以 XMind 节点本身判断，而不是按文字是否相同判断；
    * 最后一个层级列之后固定追加“用例优先级”和“执行情况”两列，
      两列都带下拉选项、默认留空，且不参与合并。
    """

    destination = Path(output_path)
    if destination.suffix.lower() != ".xlsx":
        destination = destination.with_suffix(".xlsx")
    if destination.exists() and destination.is_dir():
        raise ExportError("输出路径是一个文件夹，请指定具体的 .xlsx 文件名。")

    sheet_records: list[tuple[Sheet, list[tuple[Topic, ...]], int]] = []
    total_cases = 0
    for sheet in workbook.sheets:
        rows = flatten_sheet(sheet)
        if not rows:
            continue
        depth = max(len(row) for row in rows)
        total_cases += len(rows)
        sheet_records.append((sheet, rows, depth))

    if not sheet_records:
        raise ExportError("没有找到可以导出的叶子节点。请检查 XMind 内容。")

    if (
        max(record[2] for record in sheet_records) + _EXTRA_FIELD_COUNT
        > _EXCEL_MAX_COLUMNS
    ):
        raise ExportError("主题层级加上附加字段后超过了 Excel 的列数限制，无法导出。")

    if any(len(rows) + 1 > _EXCEL_MAX_ROWS for _, rows, _ in sheet_records):
        raise ExportError("用例数量超过了 Excel 单工作表的行数限制，无法导出。")

    excel = Workbook()
    excel.remove(excel.active)
    _set_workbook_properties(excel)
    used_sheet_names: set[str] = set()
    merged_range_count = 0

    for sheet, rows, depth in sheet_records:
        worksheet = excel.create_sheet(
            title=_unique_sheet_name(sheet.name, used_sheet_names)
        )
        worksheet.sheet_properties.tabColor = "173B5E"
        worksheet.sheet_view.showGridLines = False
        worksheet.sheet_view.zoomScale = 100

        hierarchy_headers = normalize_headers(headers, depth)
        all_headers = hierarchy_headers + list(EXTRA_HEADERS)
        total_columns = depth + _EXTRA_FIELD_COUNT
        widths = _column_widths(hierarchy_headers, rows, depth)
        widths.extend([_EXTRA_FIELD_WIDTH] * _EXTRA_FIELD_COUNT)

        _write_header(worksheet, all_headers, widths)
        _write_rows(worksheet, rows, depth, total_columns)
        merged = _merge_common_ancestors(worksheet, rows, depth)
        merged_range_count += merged
        _add_extra_field_validations(
            worksheet,
            first_data_row=_FIRST_DATA_ROW,
            last_data_row=_FIRST_DATA_ROW + len(rows) - 1,
            priority_column=depth + 1,
            execution_column=depth + 2,
        )

        _apply_table_borders(
            worksheet,
            row_count=len(rows) + 1,
            column_count=total_columns,
        )
        _set_row_heights(worksheet, all_headers, rows, widths)
        for column_index, width in enumerate(widths, start=1):
            worksheet.column_dimensions[get_column_letter(column_index)].width = width

        worksheet.freeze_panes = "A2"
        worksheet.print_title_rows = "1:1"
        worksheet.page_setup.orientation = "landscape"
        worksheet.page_setup.fitToWidth = 1
        worksheet.page_setup.fitToHeight = 0
        worksheet.sheet_properties.pageSetUpPr.fitToPage = True
        worksheet.print_area = (
            f"A1:{get_column_letter(total_columns)}{len(rows) + 1}"
        )
        worksheet.sheet_view.selection[0].activeCell = "A2"
        worksheet.sheet_view.selection[0].sqref = "A2"

    _save_workbook(excel, destination)
    return ConversionSummary(
        output_path=destination,
        sheet_count=len(sheet_records),
        case_count=total_cases,
        merged_range_count=merged_range_count,
    )


def _set_workbook_properties(workbook: Workbook) -> None:
    props = workbook.properties
    props.creator = "XMind 测试用例转换器"
    props.lastModifiedBy = "XMind 测试用例转换器"
    props.title = "测试用例"
    props.subject = "由 XMind 自动转换生成的测试用例"
    props.description = "重复的上级路径已按 XMind 节点自动合并。"


def _write_header(worksheet: Worksheet, headers: Sequence[str], widths: Sequence[float]) -> None:
    for column_index, header in enumerate(headers, start=1):
        value = _safe_text(header)
        cell = worksheet.cell(row=1, column=column_index, value=value)
        cell.data_type = "s"
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = _HEADER_ALIGNMENT
        cell.border = _HEADER_BORDER

    worksheet.row_dimensions[1].height = max(
        30.0,
        min(52.0, _max_lines(headers, widths) * 15.5 + 12),
    )


def _write_rows(
    worksheet: Worksheet,
    rows: Sequence[tuple[Topic, ...]],
    depth: int,
    total_columns: int,
) -> None:
    for row_offset, path in enumerate(rows):
        excel_row = _FIRST_DATA_ROW + row_offset
        for column_index in range(total_columns):
            value = (
                path[column_index].title
                if column_index < depth and column_index < len(path)
                else ""
            )
            cell = worksheet.cell(
                row=excel_row,
                column=column_index + 1,
                value=_safe_text(value),
            )
            cell.data_type = "s"
            cell.font = _BODY_FONT
            cell.alignment = _BODY_ALIGNMENT
            cell.border = _BODY_BORDER


def _add_extra_field_validations(
    worksheet: Worksheet,
    first_data_row: int,
    last_data_row: int,
    priority_column: int,
    execution_column: int,
) -> None:
    """为末尾两列添加 Excel 下拉选项，空白值保持允许。"""

    _add_list_validation(
        worksheet,
        column=priority_column,
        first_row=first_data_row,
        last_row=last_data_row,
        options=PRIORITY_OPTIONS,
        title="用例优先级",
        prompt="请选择用例优先级（默认留空）",
    )
    _add_list_validation(
        worksheet,
        column=execution_column,
        first_row=first_data_row,
        last_row=last_data_row,
        options=EXECUTION_OPTIONS,
        title="执行情况",
        prompt="请选择执行情况（默认留空）",
    )


def _add_list_validation(
    worksheet: Worksheet,
    column: int,
    first_row: int,
    last_row: int,
    options: Sequence[str],
    title: str,
    prompt: str,
) -> None:
    validation = DataValidation(
        type="list",
        formula1='"' + ",".join(options) + '"',
        allow_blank=True,
        showDropDown=False,
    )
    validation.errorStyle = "stop"
    validation.showErrorMessage = True
    validation.errorTitle = "输入内容不在可选范围"
    validation.error = f"请从下拉列表中选择：{'、'.join(options)}"
    validation.showInputMessage = True
    validation.promptTitle = title
    validation.prompt = prompt
    validation.add(
        f"{get_column_letter(column)}{first_row}:"
        f"{get_column_letter(column)}{last_row}"
    )
    worksheet.add_data_validation(validation)


def _merge_common_ancestors(
    worksheet: Worksheet,
    rows: Sequence[tuple[Topic, ...]],
    depth: int,
) -> int:
    """按节点身份合并连续的共同上级单元格。"""

    merged_count = 0
    for column_index in range(depth):
        start = 0
        while start < len(rows):
            if column_index >= len(rows[start]):
                start += 1
                continue
            node = rows[start][column_index]
            end = start + 1
            while (
                end < len(rows)
                and column_index < len(rows[end])
                and rows[end][column_index] is node
            ):
                end += 1

            if end - start > 1:
                worksheet.merge_cells(
                    start_row=_FIRST_DATA_ROW + start,
                    start_column=column_index + 1,
                    end_row=_FIRST_DATA_ROW + end - 1,
                    end_column=column_index + 1,
                )
                merged_count += 1
            start = end

    return merged_count


def _apply_table_borders(worksheet: Worksheet, row_count: int, column_count: int) -> None:
    """合并后统一补边框，保证合并区域的边缘完整。"""

    for row in range(1, row_count + 1):
        for column in range(1, column_count + 1):
            cell = worksheet.cell(row=row, column=column)
            if row == 1:
                cell.border = _HEADER_BORDER
            elif row == row_count:
                cell.border = Border(
                    left=_THIN_SIDE,
                    right=_THIN_SIDE,
                    top=_THIN_SIDE,
                    bottom=_MEDIUM_SIDE,
                )
            else:
                cell.border = _BODY_BORDER


def _set_row_heights(
    worksheet: Worksheet,
    headers: Sequence[str],
    rows: Sequence[tuple[Topic, ...]],
    widths: Sequence[float],
) -> None:
    for offset, path in enumerate(rows):
        excel_row = _FIRST_DATA_ROW + offset
        line_count = 1
        for column_index, width in enumerate(widths):
            if column_index < len(path):
                line_count = max(
                    line_count,
                    _estimated_lines(path[column_index].title, width),
                )
        worksheet.row_dimensions[excel_row].height = max(
            24.0,
            min(120.0, line_count * 15.5 + 7),
        )


def _column_widths(
    headers: Sequence[str],
    rows: Sequence[tuple[Topic, ...]],
    depth: int,
) -> list[float]:
    widths: list[float] = []
    for column_index in range(depth):
        widest = _max_line_width(headers[column_index])
        for path in rows:
            if column_index < len(path):
                widest = max(widest, _max_line_width(path[column_index].title))
        widths.append(min(48.0, max(12.0, widest + 3.0)))
    return widths


def _max_line_width(text: str) -> int:
    if not text:
        return 0
    return max(_visual_width(line) for line in text.split("\n"))


def _visual_width(text: str) -> int:
    width = 0
    for char in text:
        if unicodedata.east_asian_width(char) in ("W", "F"):
            width += 2
        else:
            width += 1
    return width


def _estimated_lines(text: str, width: float) -> int:
    if not text:
        return 1
    available = max(4.0, width - 1.0)
    lines = 0
    for line in text.split("\n"):
        visual = _visual_width(line)
        lines += max(1, math.ceil(visual / available))
    return max(1, lines)


def _max_lines(values: Sequence[str], widths: Sequence[float]) -> int:
    return max(
        (
            _estimated_lines(value, width)
            for value, width in zip(values, widths)
        ),
        default=1,
    )


def _safe_text(value: object) -> str:
    text = _clean_text(value)
    if len(text) > _EXCEL_MAX_CELL_CHARS:
        text = text[: _EXCEL_MAX_CELL_CHARS - 1] + "…"
    return text


def _clean_text(value: object) -> str:
    if value is None:
        return ""
    return _ILLEGAL_XML_CHARS.sub(
        "",
        str(value).replace("\r\n", "\n").replace("\r", "\n"),
    )


def _unique_sheet_name(raw_name: str, used: set[str]) -> str:
    name = _INVALID_SHEET_CHARS.sub("_", str(raw_name or "测试用例"))
    name = _CONTROL_CHARS.sub(" ", name).strip().strip("'").strip()
    if not name:
        name = "测试用例"
    if name.lower() == "history":
        name = "History_"
    name = name[:31]

    candidate = name
    index = 2
    while candidate.casefold() in used:
        suffix = f" ({index})"
        candidate = f"{name[: 31 - len(suffix)]}{suffix}"
        index += 1
    used.add(candidate.casefold())
    return candidate


def _save_workbook(workbook: Workbook, destination: Path) -> None:
    try:
        destination.parent.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise ExportError(f"无法创建输出文件夹：{destination.parent}") from exc

    temp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb",
            prefix=".xmind2case_",
            suffix=".xlsx",
            dir=destination.parent,
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
        workbook.save(temp_path)
        os.replace(temp_path, destination)
        temp_path = None
    except PermissionError as exc:
        raise ExportError(
            "没有权限写入输出文件。请关闭正在占用该文件的 Excel 窗口，"
            "并确认目标文件夹可写。"
        ) from exc
    except OSError as exc:
        raise ExportError(f"写入 Excel 文件失败：{exc}") from exc
    finally:
        if temp_path is not None:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass
        workbook.close()
