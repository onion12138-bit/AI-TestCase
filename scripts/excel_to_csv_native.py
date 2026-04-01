#!/usr/bin/env python3
"""macOS native picker wrapper for converting Excel files to CSV."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

from excel_to_csv_merge import merge_excels_to_csv, suggest_output_path


def run_osascript(script: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        ["osascript", "-e", script],
        capture_output=True,
        text=True,
        check=False,
    )


def choose_excel_files() -> list[Path]:
    script = """
set chosenFiles to choose file with prompt "选择一个或多个 Excel 文件" multiple selections allowed true
set outputText to ""
repeat with oneFile in chosenFiles
    set outputText to outputText & POSIX path of oneFile & linefeed
end repeat
return outputText
"""
    result = run_osascript(script)
    stderr_text = (result.stderr or "").strip()
    stdout_text = (result.stdout or "").strip()
    if result.returncode != 0:
        if "User canceled" in stderr_text or "(-128)" in stderr_text:
            raise SystemExit("已取消选择文件。")
        raise SystemExit(f"系统文件选择器调用失败: {stderr_text or result.stdout}")

    files = [
        Path(line.strip()).expanduser().resolve()
        for line in stdout_text.splitlines()
        if line.strip()
    ]
    if not files:
        raise SystemExit("未选择任何Excel文件。")

    invalid = [str(path) for path in files if path.suffix.lower() not in {".xlsx", ".xlsm"}]
    if invalid:
        raise SystemExit("选择结果中包含非 Excel 文件:\n" + "\n".join(invalid))
    return files


def show_dialog(title: str, message: str) -> None:
    escaped = message.replace("\\", "\\\\").replace('"', '\\"')
    script = f'display dialog "{escaped}" with title "{title}" buttons {{"确定"}} default button "确定"'
    run_osascript(script)


def main() -> None:
    if sys.platform != "darwin":
        raise SystemExit("当前原生转换入口仅支持 macOS。")

    files = choose_excel_files()
    output = suggest_output_path(files)
    source_count, row_count = merge_excels_to_csv(files, output)

    subprocess.run(["open", "-R", str(output)], check=False)
    show_dialog(
        "转换完成",
        f"已生成 CSV：\n{output}\n\n来源文件数：{source_count}\n合并行数：{row_count}",
    )
    print(f"已生成CSV: {output}")
    print(f"来源文件数: {source_count}")
    print(f"合并行数: {row_count}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(130)
