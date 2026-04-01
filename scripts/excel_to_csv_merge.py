#!/usr/bin/env python3
"""Merge multiple testcase Excel files into one CSV."""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook

CSV_HEADERS = [
    "需求",
    "模块",
    "Summary(标题)",
    "Description(描述)",
    "Priority(优先级)",
    "用例名称",
    "Step(步骤)",
    "Expected Result(期望结果)",
    "reproter(报告人)",
    "assignee(经办人)",
    "交付团队",
    "Test Suite(测试用例集)",
]

PRIORITY_DEFAULT = "Medium: P3"
REPORTER_DEFAULT = "CLIANG13"
ASSIGNEE_DEFAULT = "CLIANG13"
DELIVERY_TEAM_DEFAULT = "其他项目 - AI铭牌2.0"


def get_creation_ts(path: Path) -> float:
    stat = path.stat()
    # macOS has st_birthtime; fallback for other FS.
    return float(getattr(stat, "st_birthtime", stat.st_mtime))


def suggest_output_path(files: list[Path]) -> Path:
    """Default CSV path follows the first selected Excel file."""
    if not files:
        raise SystemExit("未选择任何Excel文件。")
    first = files[0].expanduser().resolve()
    return first.with_suffix(".csv")


def pick_files_with_dialog() -> list[Path]:
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception as exc:
        raise SystemExit(
            "无法打开文件选择弹窗，请改用 --inputs 传入 Excel 路径。"
        ) from exc

    root = tk.Tk()
    root.withdraw()
    selected = filedialog.askopenfilenames(
        title="选择一个或多个测试用例 Excel 文件",
        filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
    )
    root.destroy()
    return [Path(p) for p in selected]


def normalize_headers(values: Iterable[object]) -> list[str]:
    return [str(v).strip() if v is not None else "" for v in values]


REQUIRED_COLUMNS = ["业务规则验证点", "前置条件", "测试步骤", "预期结果"]


def detect_header_row(ws) -> tuple[int, list[str], dict[str, int]]:
    """Locate the actual header row instead of assuming a fixed row index."""
    scanned_rows: list[tuple[int, list[str]]] = []
    best_match: tuple[int, list[str], dict[str, int], int] | None = None

    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        headers = normalize_headers(row)
        if not any(headers):
            continue

        index = {name: i for i, name in enumerate(headers)}
        match_count = sum(1 for field in REQUIRED_COLUMNS if field in index)
        scanned_rows.append((row_idx, headers[:12]))

        if best_match is None or match_count > best_match[3]:
            best_match = (row_idx, headers, index, match_count)

        if match_count == len(REQUIRED_COLUMNS):
            return row_idx, headers, index

        if row_idx >= 10:
            break

    preview = "; ".join(
        f"第{row_idx}行: {' | '.join([cell for cell in headers if cell][:8])}"
        for row_idx, headers in scanned_rows
    )
    if best_match is not None and best_match[3] > 0:
        missing = [field for field in REQUIRED_COLUMNS if field not in best_match[2]]
        raise SystemExit(
            f"{ws.title} 表头未完整识别，最接近的是第 {best_match[0]} 行，仍缺少列: {', '.join(missing)}。"
            f" 已扫描内容: {preview}"
        )

    raise SystemExit(f"{ws.title} 未找到有效表头。已扫描内容: {preview}")


def read_rows_from_excel(path: Path) -> list[dict[str, str]]:
    wb = load_workbook(path, data_only=True)
    ws = wb.active

    if ws.max_row == 0:
        return []

    header_row_idx, _headers, index = detect_header_row(ws)

    out: list[dict[str, str]] = []
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        values = ["" if v is None else str(v).strip() for v in row]
        biz_rule = values[index["业务规则验证点"]] if index["业务规则验证点"] < len(values) else ""
        if not biz_rule:
            continue
        precondition = values[index["前置条件"]] if index["前置条件"] < len(values) else ""
        steps = values[index["测试步骤"]] if index["测试步骤"] < len(values) else ""
        expected = values[index["预期结果"]] if index["预期结果"] < len(values) else ""

        out.append(
            {
                "需求": "",
                "模块": "",
                "Summary(标题)": biz_rule,
                "Description(描述)": precondition,
                "Priority(优先级)": PRIORITY_DEFAULT,
                "用例名称": biz_rule,
                "Step(步骤)": steps,
                "Expected Result(期望结果)": expected,
                "reproter(报告人)": REPORTER_DEFAULT,
                "assignee(经办人)": ASSIGNEE_DEFAULT,
                "交付团队": DELIVERY_TEAM_DEFAULT,
                "Test Suite(测试用例集)": "",
            }
        )
    return out


def write_csv(path: Path, rows: list[dict[str, str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_HEADERS)
        writer.writeheader()
        writer.writerows(rows)


def merge_excels_to_csv(files: list[Path], output: Path) -> tuple[int, int]:
    """Merge multiple excel files and write one CSV.

    Returns:
        (source_file_count, merged_row_count)
    """
    if not files:
        raise SystemExit("未选择任何Excel文件。")

    for path in files:
        if not path.exists():
            raise SystemExit(f"文件不存在: {path}")
        if path.suffix.lower() not in {".xlsx", ".xlsm"}:
            raise SystemExit(f"不支持的文件类型: {path}")

    files_sorted = sorted(files, key=get_creation_ts)
    merged: list[dict[str, str]] = []
    for file_path in files_sorted:
        merged.extend(read_rows_from_excel(file_path))

    if not merged:
        raise SystemExit("未读取到可写入CSV的数据行。")

    write_csv(output, merged)
    return len(files_sorted), len(merged)


def main() -> None:
    parser = argparse.ArgumentParser(description="将多个测试用例Excel合并转换为CSV")
    parser.add_argument(
        "--inputs",
        nargs="*",
        default=[],
        help="Excel 文件路径列表；不传则弹窗选择",
    )
    parser.add_argument(
        "--output",
        default="",
        help="输出 CSV 路径；不传则默认写到首个 Excel 同目录并同名（仅扩展名改为 .csv）",
    )
    args = parser.parse_args()

    if args.inputs:
        files = [Path(p).expanduser().resolve() for p in args.inputs]
    else:
        files = pick_files_with_dialog()

    output = Path(args.output).expanduser().resolve() if str(args.output).strip() else suggest_output_path(files)
    source_count, row_count = merge_excels_to_csv(files, output)
    print(f"已生成CSV: {output}")
    print(f"来源文件数: {source_count}")
    print(f"合并行数: {row_count}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(130)
