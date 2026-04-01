#!/usr/bin/env python3
"""Local web panel for converting multiple Excel files to one CSV."""

from __future__ import annotations

import html
import io
import json
import os
import tempfile
import traceback
import urllib.parse
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from excel_to_csv_merge import read_rows_from_excel, write_csv

try:
    import cgi
except ImportError:  # pragma: no cover
    cgi = None


HOST = "127.0.0.1"
PORT = 8765
DEFAULT_OUTPUT = (Path(__file__).resolve().parent.parent / "output" / "runtime" / "merged_testcases.csv").resolve()


HTML_PAGE = """<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Excel 合并转 CSV Web</title>
  <style>
    :root {
      color-scheme: light;
      --bg: #f4f7fb;
      --card: #ffffff;
      --line: #dbe3ee;
      --text: #1f2937;
      --muted: #6b7280;
      --primary: #2563eb;
      --primary-dark: #1d4ed8;
      --ok: #166534;
      --ok-bg: #ecfdf3;
      --warn: #9a3412;
      --warn-bg: #fff7ed;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Arial, sans-serif;
      background: var(--bg);
      color: var(--text);
    }
    .page {
      max-width: 980px;
      margin: 0 auto;
      padding: 28px 20px 40px;
    }
    .title {
      font-size: 30px;
      font-weight: 700;
      margin: 0 0 8px;
    }
    .subtitle {
      color: var(--muted);
      margin: 0 0 22px;
    }
    .card {
      background: var(--card);
      border: 1px solid var(--line);
      border-radius: 16px;
      padding: 18px;
      margin-bottom: 16px;
      box-shadow: 0 8px 24px rgba(15, 23, 42, 0.04);
    }
    .dropzone {
      border: 2px dashed #93c5fd;
      background: #f8fbff;
      border-radius: 14px;
      padding: 24px;
      text-align: center;
      transition: 0.2s ease;
    }
    .dropzone.dragover {
      border-color: var(--primary);
      background: #eff6ff;
    }
    .dropzone h2 {
      margin: 0 0 8px;
      font-size: 20px;
    }
    .dropzone p {
      margin: 0;
      color: var(--muted);
    }
    .actions {
      display: flex;
      gap: 10px;
      flex-wrap: wrap;
      margin-top: 14px;
    }
    button {
      border: 1px solid var(--line);
      background: #fff;
      color: var(--text);
      border-radius: 10px;
      padding: 10px 16px;
      font-size: 14px;
      font-weight: 600;
      cursor: pointer;
    }
    button.primary {
      background: var(--primary);
      color: #fff;
      border-color: var(--primary);
    }
    button.primary:hover { background: var(--primary-dark); }
    button:disabled {
      opacity: 0.6;
      cursor: not-allowed;
    }
    .row {
      display: flex;
      gap: 10px;
      flex-wrap: wrap;
      align-items: center;
    }
    .row input[type="text"] {
      flex: 1 1 640px;
      min-width: 260px;
      border: 1px solid var(--line);
      border-radius: 10px;
      padding: 11px 12px;
      font-size: 14px;
      background: #fff;
    }
    .meta {
      display: flex;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 10px;
      flex-wrap: wrap;
    }
    .meta strong {
      font-size: 16px;
    }
    .hint {
      color: var(--muted);
      font-size: 13px;
    }
    .file-list {
      border: 1px solid var(--line);
      border-radius: 12px;
      overflow: hidden;
    }
    .file-item {
      display: flex;
      justify-content: space-between;
      gap: 12px;
      padding: 12px 14px;
      border-top: 1px solid #eef2f7;
      align-items: center;
      background: #fff;
    }
    .file-item:first-child { border-top: 0; }
    .file-name {
      font-weight: 600;
      overflow-wrap: anywhere;
    }
    .file-size {
      color: var(--muted);
      white-space: nowrap;
    }
    .empty {
      padding: 18px 14px;
      color: var(--muted);
      background: #fbfdff;
    }
    .status {
      padding: 12px 14px;
      border-radius: 12px;
      font-size: 14px;
      margin-top: 12px;
      white-space: pre-wrap;
    }
    .status.ok {
      background: var(--ok-bg);
      color: var(--ok);
      border: 1px solid #bbf7d0;
    }
    .status.warn {
      background: var(--warn-bg);
      color: var(--warn);
      border: 1px solid #fdba74;
    }
    .log {
      margin-top: 12px;
      border: 1px solid var(--line);
      border-radius: 12px;
      padding: 12px 14px;
      min-height: 110px;
      background: #fbfdff;
      font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
      font-size: 13px;
      white-space: pre-wrap;
    }
  </style>
</head>
<body>
  <div class="page">
    <h1 class="title">Excel 合并转 CSV</h1>
    <p class="subtitle">浏览器版本地面板。支持拖拽或选择多个 Excel 文件，按文件顺序合并为一个 CSV。浏览器无法自动识别你本地原文件夹，如需原目录回写请使用桌面版。</p>

    <div class="card">
      <div id="dropzone" class="dropzone">
        <h2>拖拽 Excel 文件到这里</h2>
        <p>或点击下方按钮选择 `.xlsx` / `.xlsm` 文件</p>
        <div class="actions" style="justify-content:center;">
          <button id="pickFilesBtn" type="button" class="primary">选择文件</button>
          <button id="clearFilesBtn" type="button">清空列表</button>
        </div>
        <input id="fileInput" type="file" accept=".xlsx,.xlsm" multiple hidden>
      </div>
    </div>

    <div class="card">
      <div class="meta">
        <strong>已选文件</strong>
        <span id="fileCount" class="hint">0 个文件</span>
      </div>
      <div id="fileList" class="file-list">
        <div class="empty">暂无已选文件</div>
      </div>
    </div>

    <div class="card">
      <div class="meta">
        <strong>输出 CSV 路径</strong>
        <span class="hint">文件名会跟随首个文件；浏览器限制下目录需手动确认</span>
      </div>
      <div class="row">
        <input id="outputPath" type="text" value="__DEFAULT_OUTPUT__">
        <button id="chooseOutputBtn" type="button">选择路径</button>
        <button id="convertBtn" type="button" class="primary">开始转换</button>
      </div>
      <div id="status" class="status warn">等待添加文件。</div>
      <div id="log" class="log">Web 面板已启动。</div>
    </div>
  </div>

  <script>
    const fileInput = document.getElementById("fileInput");
    const pickFilesBtn = document.getElementById("pickFilesBtn");
    const clearFilesBtn = document.getElementById("clearFilesBtn");
    const chooseOutputBtn = document.getElementById("chooseOutputBtn");
    const convertBtn = document.getElementById("convertBtn");
    const dropzone = document.getElementById("dropzone");
    const fileList = document.getElementById("fileList");
    const fileCount = document.getElementById("fileCount");
    const outputPath = document.getElementById("outputPath");
    const statusBox = document.getElementById("status");
    const logBox = document.getElementById("log");

    let files = [];

    function formatSize(bytes) {
      if (bytes < 1024) return bytes + " B";
      if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
      return (bytes / (1024 * 1024)).toFixed(1) + " MB";
    }

    function setStatus(message, kind = "warn") {
      statusBox.className = "status " + kind;
      statusBox.textContent = message;
    }

    function appendLog(message) {
      const now = new Date().toLocaleTimeString();
      logBox.textContent += "\\n[" + now + "] " + message;
      logBox.scrollTop = logBox.scrollHeight;
    }

    function mergeFiles(incoming) {
      const map = new Map(files.map(file => [file.name + "::" + file.size + "::" + file.lastModified, file]));
      for (const file of incoming) {
        if (!/\\.(xlsx|xlsm)$/i.test(file.name)) {
          appendLog("跳过非 Excel 文件: " + file.name);
          continue;
        }
        const key = file.name + "::" + file.size + "::" + file.lastModified;
        map.set(key, file);
      }
      files = Array.from(map.values()).sort((a, b) => a.lastModified - b.lastModified || a.name.localeCompare(b.name));
      renderFiles();
    }

    function renderFiles() {
      fileCount.textContent = files.length + " 个文件";
      if (!files.length) {
        fileList.innerHTML = '<div class="empty">暂无已选文件</div>';
        setStatus("等待添加文件。", "warn");
        return;
      }
      syncSuggestedOutputName();
      fileList.innerHTML = files.map((file, index) => `
        <div class="file-item">
          <div>
            <div class="file-name">${index + 1}. ${escapeHtml(file.name)}</div>
            <div class="hint">修改时间: ${new Date(file.lastModified).toLocaleString()}</div>
          </div>
          <div class="file-size">${formatSize(file.size)}</div>
        </div>
      `).join("");
      setStatus("已添加 " + files.length + " 个文件。", "ok");
    }

    function syncSuggestedOutputName() {
      if (!files.length) return;
      const first = files[0];
      const baseName = first.name.replace(/\.[^.]+$/, "") + ".csv";
      const current = outputPath.value.trim();
      if (!current) {
        outputPath.value = baseName;
        return;
      }
      const normalized = current.replaceAll("\\\\", "/");
      const slashIndex = normalized.lastIndexOf("/");
      if (slashIndex >= 0) {
        outputPath.value = current.slice(0, slashIndex + 1) + baseName;
      } else {
        outputPath.value = baseName;
      }
    }

    function escapeHtml(text) {
      return text
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;");
    }

    pickFilesBtn.addEventListener("click", () => fileInput.click());
    clearFilesBtn.addEventListener("click", () => {
      files = [];
      fileInput.value = "";
      renderFiles();
      appendLog("文件列表已清空。");
    });

    fileInput.addEventListener("change", (event) => {
      mergeFiles(Array.from(event.target.files || []));
      appendLog("已从文件选择器读取 " + (event.target.files || []).length + " 个文件。");
    });

    ["dragenter", "dragover"].forEach((name) => {
      dropzone.addEventListener(name, (event) => {
        event.preventDefault();
        dropzone.classList.add("dragover");
      });
    });
    ["dragleave", "drop"].forEach((name) => {
      dropzone.addEventListener(name, (event) => {
        event.preventDefault();
        dropzone.classList.remove("dragover");
      });
    });
    dropzone.addEventListener("drop", (event) => {
      mergeFiles(Array.from(event.dataTransfer.files || []));
      appendLog("已从拖拽区域读取 " + (event.dataTransfer.files || []).length + " 个文件。");
    });

    chooseOutputBtn.addEventListener("click", async () => {
      chooseOutputBtn.disabled = true;
      try {
        const response = await fetch("/api/choose-output", { method: "POST" });
        const payload = await response.json();
        if (!response.ok) throw new Error(payload.error || "选择路径失败");
        if (payload.output_path) {
          outputPath.value = payload.output_path;
          setStatus("已更新输出路径。", "ok");
          appendLog("输出路径已更新: " + payload.output_path);
        }
      } catch (error) {
        setStatus(String(error), "warn");
        appendLog("选择路径失败: " + error);
      } finally {
        chooseOutputBtn.disabled = false;
      }
    });

    convertBtn.addEventListener("click", async () => {
      if (!files.length) {
        setStatus("请先添加至少一个 Excel 文件。", "warn");
        return;
      }
      convertBtn.disabled = true;
      setStatus("正在转换，请稍候...", "warn");
      appendLog("开始上传并转换，共 " + files.length + " 个文件。");

      try {
        const form = new FormData();
        form.append("output_path", outputPath.value.trim());
        files.forEach((file) => {
          form.append("files", file, file.name);
          form.append("last_modified", String(file.lastModified));
        });

        const response = await fetch("/api/convert", {
          method: "POST",
          body: form,
        });
        const payload = await response.json();
        if (!response.ok) throw new Error(payload.error || "转换失败");

        setStatus(
          "转换成功\\n输出文件: " + payload.output_path + "\\n来源文件数: " + payload.source_count + "\\n合并行数: " + payload.row_count,
          "ok"
        );
        appendLog("转换成功: " + payload.output_path);
      } catch (error) {
        setStatus(String(error), "warn");
        appendLog("转换失败: " + error);
      } finally {
        convertBtn.disabled = false;
      }
    });

    renderFiles();
  </script>
</body>
</html>
"""


def choose_output_path(current_value: str) -> str | None:
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception:
        return None

    current = Path(current_value).expanduser()
    root = tk.Tk()
    root.withdraw()
    root.update()
    selected = filedialog.asksaveasfilename(
        title="选择 CSV 输出路径",
        defaultextension=".csv",
        initialfile=current.name if current.name else "merged_testcases.csv",
        initialdir=str(current.parent if current.parent.exists() else Path.cwd()),
        filetypes=[("CSV files", "*.csv")],
    )
    root.destroy()
    return selected or None


def json_bytes(payload: dict[str, object], status: HTTPStatus = HTTPStatus.OK) -> tuple[int, bytes]:
    return status.value, json.dumps(payload, ensure_ascii=False).encode("utf-8")


def merge_uploaded_excels(files: list[tuple[Path, int]], output: Path) -> tuple[int, int]:
    if not files:
        raise SystemExit("未选择任何 Excel 文件。")

    merged: list[dict[str, str]] = []
    files_sorted = sorted(files, key=lambda item: item[1])
    for path, _last_modified in files_sorted:
        merged.extend(read_rows_from_excel(path))

    if not merged:
        raise SystemExit("未读取到可写入 CSV 的数据行。")

    write_csv(output, merged)
    return len(files_sorted), len(merged)


class RequestHandler(BaseHTTPRequestHandler):
    server_version = "ExcelCsvWeb/1.0"

    def _send(self, body: bytes, *, status: int = 200, content_type: str = "text/html; charset=utf-8") -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:  # noqa: N802
        if self.path not in {"/", "/index.html"}:
            self._send(b"Not Found", status=404, content_type="text/plain; charset=utf-8")
            return

        body = HTML_PAGE.replace("__DEFAULT_OUTPUT__", html.escape(str(DEFAULT_OUTPUT))).encode("utf-8")
        self._send(body)

    def do_POST(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/api/choose-output":
            output_path = choose_output_path(str(DEFAULT_OUTPUT))
            status, body = json_bytes({"output_path": output_path or str(DEFAULT_OUTPUT)})
            self._send(body, status=status, content_type="application/json; charset=utf-8")
            return

        if parsed.path == "/api/convert":
            self.handle_convert()
            return

        self._send(b'{"error":"Not Found"}', status=404, content_type="application/json; charset=utf-8")

    def handle_convert(self) -> None:
        if cgi is None:
            status, body = json_bytes({"error": "当前 Python 环境不支持 multipart 解析。"}, HTTPStatus.INTERNAL_SERVER_ERROR)
            self._send(body, status=status, content_type="application/json; charset=utf-8")
            return

        try:
            form = cgi.FieldStorage(
                fp=self.rfile,
                headers=self.headers,
                environ={
                    "REQUEST_METHOD": "POST",
                    "CONTENT_TYPE": self.headers.get("Content-Type", ""),
                },
            )

            output_raw = form.getfirst("output_path", str(DEFAULT_OUTPUT))
            output_path = Path(output_raw).expanduser().resolve()

            file_items = form["files"] if "files" in form else []
            if isinstance(file_items, list):
                uploaded = file_items
            elif file_items is not None:
                uploaded = [file_items]
            else:
                uploaded = []

            last_modified_raw = form["last_modified"] if "last_modified" in form else []
            if isinstance(last_modified_raw, list):
                last_modified_values = [int(item.value) for item in last_modified_raw]
            elif last_modified_raw is not None:
                last_modified_values = [int(last_modified_raw.value)]
            else:
                last_modified_values = []

            with tempfile.TemporaryDirectory(prefix="excel_csv_web_") as tmpdir:
                saved_files: list[tuple[Path, int]] = []
                for index, item in enumerate(uploaded):
                    if not getattr(item, "filename", ""):
                        continue
                    filename = Path(item.filename).name
                    suffix = Path(filename).suffix.lower()
                    if suffix not in {".xlsx", ".xlsm"}:
                        raise SystemExit(f"不支持的文件类型: {filename}")

                    data = item.file.read()
                    if not isinstance(data, bytes):
                        data = data.encode("utf-8")

                    temp_path = Path(tmpdir) / f"{index:03d}_{filename}"
                    temp_path.write_bytes(data)
                    last_modified = last_modified_values[index] if index < len(last_modified_values) else index
                    saved_files.append((temp_path, last_modified))

                source_count, row_count = merge_uploaded_excels(saved_files, output_path)

            status, body = json_bytes(
                {
                    "ok": True,
                    "output_path": str(output_path),
                    "source_count": source_count,
                    "row_count": row_count,
                }
            )
            self._send(body, status=status, content_type="application/json; charset=utf-8")
        except SystemExit as exc:
            status, body = json_bytes({"error": str(exc)}, HTTPStatus.BAD_REQUEST)
            self._send(body, status=status, content_type="application/json; charset=utf-8")
        except Exception as exc:  # pragma: no cover
            detail = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
            status, body = json_bytes(
                {
                    "error": f"{exc}\n\n{detail}",
                },
                HTTPStatus.INTERNAL_SERVER_ERROR,
            )
            self._send(body, status=status, content_type="application/json; charset=utf-8")

    def log_message(self, format: str, *args) -> None:  # noqa: A003
        return


def main() -> None:
    port = int(os.environ.get("EXCEL_TO_CSV_WEB_PORT", str(PORT)))
    server = ThreadingHTTPServer((HOST, port), RequestHandler)
    url = f"http://{HOST}:{port}/"
    print(f"Web 面板已启动: {url}")
    if os.environ.get("EXCEL_TO_CSV_OPEN_BROWSER", "1") != "0":
        webbrowser.open(url)
    server.serve_forever()


if __name__ == "__main__":
    main()
