"""XMind 测试用例转换器入口。

正常双击启动图形界面；也提供无界面的命令行模式，便于批处理：

    XMind测试用例转换器.exe --cli 输入.xmind -o 输出.xlsx
"""

from __future__ import annotations

import argparse
import ctypes
import logging
import sys
from pathlib import Path

from xmind2case import APP_NAME
from xmind2case.exporter import export_to_excel, flatten_sheet
from xmind2case.parser import parse_xmind
from xmind2case.runtime import enable_windows_dpi_awareness, setup_logging


def _run_cli(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(
        prog="XMind测试用例转换器",
        description="把 XMind 文件转换为带合并单元格的 Excel 测试用例。",
    )
    parser.add_argument("--cli", action="store_true", help="启用命令行模式")
    parser.add_argument("input", help="输入 .xmind 文件")
    parser.add_argument("-o", "--output", required=True, help="输出 .xlsx 文件")
    parser.add_argument(
        "--headers",
        default="",
        help='自定义表头，使用逗号分隔，例如 "模块,子模块,测试点"',
    )
    args = parser.parse_args(argv)

    logger = logging.getLogger("xmind2case")
    try:
        workbook = parse_xmind(args.input)
        depth = max(
            (len(row) for sheet in workbook.sheets for row in flatten_sheet(sheet)),
            default=0,
        )
        headers = [
            item.strip()
            for item in args.headers.replace("，", ",").split(",")
            if item.strip()
        ]
        if len(headers) < depth:
            headers.extend([""] * (depth - len(headers)))
        summary = export_to_excel(workbook, headers[:depth], args.output)
        print(
            f"已生成：{summary.output_path} "
            f"({summary.sheet_count} 个工作表，{summary.case_count} 条用例，"
            f"{summary.merged_range_count} 处合并)"
        )
        return 0
    except Exception as exc:
        logger.exception("命令行转换失败")
        print(f"转换失败：{exc}", file=sys.stderr)
        return 1


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    setup_logging()
    enable_windows_dpi_awareness()

    if "--cli" in args:
        return _run_cli(args)

    initial_file: Path | None = None
    for argument in args:
        candidate = Path(argument)
        if not argument.startswith("-") and candidate.is_file():
            initial_file = candidate
            break

    try:
        from xmind2case.ui import ConverterApp

        app = ConverterApp(initial_file=initial_file)
        app.mainloop()
        return 0
    except Exception as exc:
        logging.getLogger("xmind2case").exception("程序启动失败")
        message = f"程序启动失败：{exc}"
        try:
            ctypes.windll.user32.MessageBoxW(
                0,
                message,
                APP_NAME,
                0x10,
            )
        except Exception:
            print(message, file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
