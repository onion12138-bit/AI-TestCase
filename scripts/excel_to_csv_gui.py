#!/usr/bin/env python3
"""GUI panel for converting multiple Excel files to CSV."""

from __future__ import annotations

import subprocess
import sys
import traceback
import urllib.parse
from pathlib import Path
import tkinter as tk
from tkinter import TclError
from tkinter import filedialog, messagebox

from excel_to_csv_merge import merge_excels_to_csv, suggest_output_path


BG = "#f6f8fb"
CARD_BG = "#ffffff"
TEXT = "#1f2937"
SUBTEXT = "#6b7280"
PRIMARY = "#2563eb"
PRIMARY_TEXT = "#ffffff"


class ExcelToCsvApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Excel 合并转 CSV v2")
        self.root.geometry("980x700")
        self.root.minsize(920, 620)
        self.root.configure(bg=BG)

        self.files: list[Path] = []
        self.output_auto = True
        self.output_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="请选择 Excel 文件后点击“开始转换”。")
        self.count_var = tk.StringVar(value="已选文件：0")
        self.summary_var = tk.StringVar(value="已添加文件：暂无")
        self.selected_names_var = tk.StringVar(value="当前文件名：暂无")
        self.selected_name_entry_var = tk.StringVar(value="")
        self.path_var = tk.StringVar(value="文件路径：暂无")
        self.debug_log_path = (
            Path(__file__).resolve().parent.parent / "output" / "runtime" / "excel_to_csv_gui.log"
        ).resolve()

        self._build_ui()
        self.root.report_callback_exception = self.handle_callback_exception
        self.log(f"调试日志文件：{self.debug_log_path}")

    def _build_ui(self) -> None:
        wrapper = tk.Frame(self.root, bg=BG, padx=18, pady=18)
        wrapper.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            wrapper,
            text="Excel 合并转 CSV v2",
            font=("Arial", 20, "bold"),
            bg=BG,
            fg=TEXT,
        ).pack(anchor="w")

        tk.Label(
            wrapper,
            text="v2 界面：添加一个或多个 Excel 文件，按创建时间正序合并为单个 CSV；默认导出到首个文件原目录且同名。",
            font=("Arial", 11),
            bg=BG,
            fg=SUBTEXT,
        ).pack(anchor="w", pady=(6, 12))

        btn_row = tk.Frame(wrapper, bg=BG, pady=4)
        btn_row.pack(fill=tk.X, pady=(0, 12))
        self._make_button(btn_row, "添加文件", self.add_files).pack(side=tk.LEFT)
        self._make_button(btn_row, "移除选中", self.remove_selected).pack(side=tk.LEFT, padx=10)
        self._make_button(btn_row, "清空列表", self.clear_files).pack(side=tk.LEFT)
        self._make_button(
            btn_row,
            "开始转换",
            self.convert,
            width=18,
            bg=PRIMARY,
            fg=PRIMARY_TEXT,
        ).pack(side=tk.RIGHT)

        info_card = tk.Frame(wrapper, bg=CARD_BG, bd=1, relief=tk.SOLID, padx=12, pady=12)
        info_card.pack(fill=tk.X, pady=(0, 12))

        info_header = tk.Frame(info_card, bg=CARD_BG)
        info_header.pack(fill=tk.X, pady=(0, 8))
        tk.Label(info_header, text="当前选择", font=("Arial", 13, "bold"), bg=CARD_BG, fg=TEXT).pack(side=tk.LEFT)
        tk.Label(info_header, textvariable=self.count_var, font=("Arial", 10), bg=CARD_BG, fg=SUBTEXT).pack(
            side=tk.RIGHT
        )

        tk.Label(info_card, text="当前文件名", font=("Arial", 11, "bold"), bg=CARD_BG, fg=TEXT).pack(anchor="w")
        self.current_name_entry = tk.Entry(
            info_card,
            textvariable=self.selected_name_entry_var,
            font=("Arial", 13, "bold"),
            relief=tk.SOLID,
            bd=1,
            state="readonly",
            readonlybackground="#fff7cc",
            fg="#000000",
            disabledforeground="#000000",
        )
        self.current_name_entry.pack(fill=tk.X, pady=(6, 10))

        tk.Label(info_card, text="当前文件路径", font=("Arial", 11, "bold"), bg=CARD_BG, fg=TEXT).pack(anchor="w")
        self.current_path_entry = tk.Entry(
            info_card,
            textvariable=self.path_var,
            font=("Arial", 11),
            relief=tk.SOLID,
            bd=1,
            state="readonly",
            readonlybackground="#f8fafc",
            fg="#111827",
            disabledforeground="#111827",
        )
        self.current_path_entry.pack(fill=tk.X, pady=(6, 10))

        tk.Label(info_card, text="输出 CSV 路径", font=("Arial", 11, "bold"), bg=CARD_BG, fg=TEXT).pack(anchor="w")
        out_row = tk.Frame(info_card, bg=CARD_BG)
        out_row.pack(fill=tk.X, pady=(6, 0))
        self.output_entry = tk.Entry(
            out_row,
            textvariable=self.output_var,
            font=("Arial", 11),
            relief=tk.SOLID,
            bd=1,
        )
        self.output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._make_button(out_row, "选择路径", self.choose_output, width=12).pack(side=tk.LEFT, padx=(10, 0))

        list_card = tk.Frame(wrapper, bg=CARD_BG, bd=1, relief=tk.SOLID, padx=12, pady=12)
        list_card.pack(fill=tk.BOTH, expand=True, pady=(0, 12))
        tk.Label(list_card, text="文件列表", font=("Arial", 12, "bold"), bg=CARD_BG, fg=TEXT).pack(anchor="w")
        tk.Label(list_card, textvariable=self.summary_var, font=("Arial", 10), bg=CARD_BG, fg=SUBTEXT).pack(
            anchor="w", pady=(4, 8)
        )
        list_frame = tk.Frame(list_card, bg=CARD_BG)
        list_frame.pack(fill=tk.BOTH, expand=True)
        self.file_listbox = tk.Listbox(
            list_frame,
            height=6,
            font=("Arial", 11),
            bg="#ffffff",
            fg="#000000",
            relief=tk.SOLID,
            bd=1,
            activestyle="none",
            selectmode=tk.SINGLE,
            selectbackground="#dbeafe",
            selectforeground="#111827",
            exportselection=False,
        )
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.file_listbox.bind("<<ListboxSelect>>", self.on_file_select)
        scrollbar = tk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.file_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_listbox.configure(yscrollcommand=scrollbar.set)

        status_card = tk.Frame(wrapper, bg=CARD_BG, bd=1, relief=tk.SOLID, padx=12, pady=10)
        status_card.pack(fill=tk.X)
        tk.Label(status_card, text="状态与日志", font=("Arial", 12, "bold"), bg=CARD_BG, fg=TEXT).pack(anchor="w")
        tk.Label(status_card, textvariable=self.status_var, font=("Arial", 10), bg=CARD_BG, fg="#0d47a1").pack(
            anchor="w", pady=(6, 8)
        )
        self.log_text = tk.Text(
            status_card,
            height=4,
            font=("Menlo", 10),
            bg="#f9fafb",
            fg=TEXT,
            relief=tk.SOLID,
            bd=1,
            wrap="word",
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
        self.log("v2 面板已启动。请点击“添加文件”。")
        self.refresh_list()

    def _make_button(
        self,
        parent: tk.Widget,
        text: str,
        command,
        *,
        width: int = 14,
        bg: str = "#ffffff",
        fg: str = TEXT,
    ) -> tk.Button:
        return tk.Button(
            parent,
            text=text,
            command=command,
            width=width,
            font=("Arial", 11, "bold"),
            bg=bg,
            fg=fg,
            activebackground=bg,
            activeforeground=fg,
            relief=tk.SOLID,
            bd=1,
            padx=8,
            pady=6,
            highlightthickness=0,
        )

    def log(self, message: str) -> None:
        self.debug_log_path.parent.mkdir(parents=True, exist_ok=True)
        with self.debug_log_path.open("a", encoding="utf-8") as f:
            f.write(message + "\n")
        try:
            if hasattr(self, "log_text") and self.log_text.winfo_exists():
                self.log_text.insert(tk.END, message + "\n")
                self.log_text.see(tk.END)
        except TclError:
            # 日志面板失效时仍保留文件日志，不中断主流程
            pass

    def handle_callback_exception(self, exc_type, exc_value, exc_traceback) -> None:
        detail = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
        self.status_var.set("GUI 发生异常，请查看日志。")
        self.log(f"GUI 回调异常：{detail}")
        messagebox.showerror("程序异常", detail)

    def pick_files_macos_native(self) -> list[Path]:
        if sys.platform != "darwin":
            return []

        script = """
set chosenFiles to choose file with prompt "选择 Excel 文件" of type {"org.openxmlformats.spreadsheetml.sheet", "com.microsoft.excel.xlsm"} multiple selections allowed true
set outputText to ""
repeat with oneFile in chosenFiles
    set outputText to outputText & POSIX path of oneFile & linefeed
end repeat
return outputText
"""
        try:
            result = subprocess.run(
                ["osascript", "-e", script],
                capture_output=True,
                text=True,
                check=False,
            )
        except Exception as exc:
            self.log(f"macOS 原生文件选择器调用失败，改用 Tk：{exc}")
            return []

        stderr_text = (result.stderr or "").strip()
        stdout_text = (result.stdout or "").strip()
        if result.returncode != 0:
            if "User canceled" in stderr_text or "(-128)" in stderr_text:
                return []
            self.log(f"macOS 原生文件选择器失败，改用 Tk。stderr={stderr_text}")
            return []

        paths = [
            Path(line.strip()).expanduser().resolve()
            for line in stdout_text.splitlines()
            if line.strip()
        ]
        if paths:
            self.log(f"macOS 原生文件选择器返回 {len(paths)} 项。")
        return paths

    def normalize_single_path(self, raw_item: object) -> Path | None:
        raw = str(raw_item).strip()
        if not raw:
            return None
        if raw.startswith("{") and raw.endswith("}") and len(raw) >= 2:
            raw = raw[1:-1].strip()
        if raw.startswith('"') and raw.endswith('"') and len(raw) >= 2:
            raw = raw[1:-1].strip()
        if raw.startswith("file://"):
            raw = urllib.parse.unquote(urllib.parse.urlparse(raw).path)
        if not raw:
            return None
        path = Path(raw).expanduser()
        return path.resolve() if path.exists() else path.absolute()

    def normalize_selected_paths(self, selected: object) -> list[Path]:
        if not selected:
            return []

        if isinstance(selected, str):
            raw_items = list(self.root.tk.splitlist(selected))
        else:
            raw_items = [str(item) for item in selected]

        paths: list[Path] = []
        for raw_item in raw_items:
            path = self.normalize_single_path(raw_item)
            if path is not None:
                paths.append(path)
        return paths

    def pick_files(self) -> list[Path]:
        selected_paths = self.pick_files_macos_native()
        if selected_paths:
            return selected_paths

        selected_paths: list[Path] = []
        raw_debug: object | None = None

        try:
            handles = filedialog.askopenfiles(
                title="选择 Excel 文件",
                filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
                parent=self.root,
                mode="rb",
            )
        except Exception as exc:
            handles = []
            self.log(f"askopenfiles 调用失败，改用 askopenfilenames：{exc}")

        if handles:
            try:
                selected_paths = [Path(handle.name).expanduser().resolve() for handle in handles if getattr(handle, "name", "")]
            finally:
                for handle in handles:
                    try:
                        handle.close()
                    except Exception:
                        pass
            self.log(f"askopenfiles 返回 {len(selected_paths)} 项。")
            return selected_paths

        raw_debug = filedialog.askopenfilenames(
            title="选择 Excel 文件",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
            parent=self.root,
        )
        if not raw_debug:
            return []

        selected_paths = self.normalize_selected_paths(raw_debug)
        if not selected_paths:
            self.log(f"askopenfilenames 原始返回值：{raw_debug!r}")
            self.status_var.set("文件选择器返回了内容，但未能解析出有效路径。")
        else:
            self.log(f"askopenfilenames 返回 {len(selected_paths)} 项。")
        return selected_paths

    def add_files(self) -> None:
        selected_paths = self.pick_files()
        if not selected_paths:
            self.status_var.set("未选择文件。")
            self.log("文件选择已取消。")
            return

        added = 0
        skipped = 0
        for path in selected_paths:
            if path.suffix.lower() not in {".xlsx", ".xlsm"}:
                skipped += 1
                self.log(f"跳过非Excel：{path}")
                continue
            if path in self.files:
                skipped += 1
                self.log(f"跳过重复：{path}")
                continue
            self.files.append(path)
            added += 1
            self.log(f"添加成功：{path}")

        self.refresh_list()
        self.root.update_idletasks()
        self.root.update()
        if added > 0:
            if self.output_auto:
                self.sync_auto_output()
            preview = "，".join([p.name for p in self.files[-min(3, added) :]])
            self.status_var.set(f"已添加 {added} 个文件：{preview}")
            output_preview = self.output_var.get().strip() or str(suggest_output_path(self.files))
            messagebox.showinfo(
                "文件添加成功",
                f"已添加 {added} 个文件：\n{preview}\n\n输出文件：\n{output_preview}",
            )
        else:
            self.status_var.set("未添加任何有效 Excel 文件。")
            messagebox.showwarning(
                "未添加成功",
                "未添加任何有效 Excel 文件。\n请查看下方日志，里面会记录文件选择器返回了什么。",
            )
        if skipped > 0:
            self.log(f"本次跳过 {skipped} 个文件（重复或非Excel）。")

    def remove_selected(self) -> None:
        if not self.files:
            self.status_var.set("当前没有可移除的文件。")
            return
        selection = self.file_listbox.curselection()
        remove_idx = selection[0] if selection else len(self.files) - 1
        removed = self.files.pop(remove_idx)
        if self.output_auto:
            self.sync_auto_output()
        self.refresh_list()
        self.status_var.set(f"已移除文件：{removed.name}")
        self.log(f"移除文件：{removed}")

    def clear_files(self) -> None:
        self.files.clear()
        if self.output_auto:
            self.sync_auto_output()
        self.refresh_list()
        self.status_var.set("已清空文件列表。")
        self.log("文件列表已清空。")

    def choose_output(self) -> None:
        current = Path(self.output_var.get()).expanduser()
        target = filedialog.asksaveasfilename(
            title="选择 CSV 输出路径",
            defaultextension=".csv",
            initialfile=current.name if current.name else "merged_testcases.csv",
            initialdir=str(current.parent if current.parent.exists() else Path.cwd()),
            filetypes=[("CSV files", "*.csv")],
        )
        if target:
            self.output_auto = False
            self.output_var.set(target)
            self.status_var.set("已更新输出路径。")
            self.log(f"输出路径：{target}")

    def sync_auto_output(self) -> None:
        if not self.files:
            self.output_var.set("")
            return
        output = suggest_output_path(self.files)
        self.output_var.set(str(output))
        self.log(f"已自动设置输出路径：{output}")

    def refresh_list(self) -> None:
        self.file_listbox.delete(0, tk.END)
        if not self.files:
            self.root.title("Excel 合并转 CSV v2")
            self.summary_var.set("已添加文件：暂无")
            self.selected_names_var.set("当前文件名：暂无")
            self.selected_name_entry_var.set("")
            self.path_var.set("")
        else:
            self.root.title(f"Excel 合并转 CSV v2 - 已选 {len(self.files)} 个文件")
            names = [p.name for p in self.files]
            summary_lines = [f"{idx + 1}. {name}" for idx, name in enumerate(names)]
            self.summary_var.set("\n".join(summary_lines))
            self.selected_names_var.set("当前文件名：" + "；".join(names))
            self.selected_name_entry_var.set(names[0])
            for idx, p in enumerate(self.files, start=1):
                self.file_listbox.insert(tk.END, f"{idx}. {p.name}")
            self.path_var.set(str(self.files[0]))
        self.count_var.set(f"已选文件：{len(self.files)}")
        self.root.update_idletasks()

    def on_file_select(self, _event: object | None = None) -> None:
        selection = self.file_listbox.curselection()
        if not selection:
            return
        file_idx = selection[0]
        if 0 <= file_idx < len(self.files):
            self.path_var.set(str(self.files[file_idx]))

    def convert(self) -> None:
        if not self.files:
            messagebox.showwarning("提示", "请先添加至少一个 Excel 文件。")
            return

        invalid = [str(p) for p in self.files if not p.exists()]
        if invalid:
            self.log("存在不可访问文件。")
            messagebox.showerror("文件不存在", "以下文件不存在或不可访问：\n\n" + "\n".join(invalid))
            return

        output = (
            Path(self.output_var.get()).expanduser().resolve()
            if self.output_var.get().strip()
            else suggest_output_path(self.files)
        )
        try:
            self.log(f"开始转换，输出路径：{output}")
            source_count, row_count = merge_excels_to_csv(self.files, output)
        except Exception as exc:
            self.status_var.set("转换失败，请查看错误信息。")
            self.log(f"转换失败：{exc}")
            messagebox.showerror("转换失败", f"{exc}\n\n{traceback.format_exc()}")
            return

        self.status_var.set(f"转换成功：{output}")
        self.log(f"转换完成：来源文件 {source_count} 个，合并 {row_count} 行。")
        messagebox.showinfo(
            "转换完成",
            f"CSV 已生成：\n{output}\n\n来源文件数：{source_count}\n合并行数：{row_count}",
        )


def main() -> None:
    root = tk.Tk()
    app = ExcelToCsvApp(root)
    _ = app
    root.mainloop()


if __name__ == "__main__":
    main()
