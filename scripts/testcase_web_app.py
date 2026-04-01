#!/usr/bin/env python3
"""Web panel: upload docs/images + prompt, generate testcase Excel via Tongyi."""

from __future__ import annotations

import cgi
import html
import json
import mimetypes
import re
import socket
import threading
import sys
import tempfile
import time
import traceback
import urllib.parse
import urllib.error
import urllib.request
import uuid
import zipfile
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from generate_testcases_with_llm import call_llm, read_yaml, resolve_api_key, rows_from_llm_json

try:
    from pypdf import PdfReader  # type: ignore
except Exception:  # pragma: no cover
    PdfReader = None

HOST = "127.0.0.1"
PORT = 8788
ROOT = Path(__file__).resolve().parent.parent
DEFAULT_OUTPUT_DIR = (Path.home() / "Desktop").resolve()
CONFIG_PATH = ROOT / "config" / "testcase_config.yaml"
MAPPING_PATH = ROOT / "config" / "field_mapping.yaml"

DOC_EXTS = {".md", ".txt", ".pdf", ".docx", ".doc", ".xlsx", ".xlsm", ".xls", ".csv"}
IMG_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"}
REQ_ACCEPT = ".pdf,.doc,.docx,.xls,.xlsx,.xlsm,.csv,.txt,.md,.png,.jpg,.jpeg,.webp,.bmp,.gif"
MAX_TASKS = 30
DEFAULT_PROMPT_PREFIX = "你是一名资深测试工程师。"

TASKS: dict[str, dict[str, Any]] = {}
TASK_ORDER: list[str] = []
TASK_LOCK = threading.Lock()


HTML_PAGE = """<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>需求转测试用例 Web 面板</title>
  <style>
    :root {
      --bg1: #eef2ff;
      --bg2: #f8fafc;
      --card: #ffffff;
      --line: #dbe4f0;
      --text: #0f172a;
      --muted: #64748b;
      --primary: #2563eb;
      --primary2: #4f46e5;
      --okbg: #ecfdf3;
      --ok: #166534;
      --warnbg: #fff7ed;
      --warn: #9a3412;
      --radius: 14px;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "PingFang SC", Arial, sans-serif;
      color: var(--text);
      background: radial-gradient(circle at top right, var(--bg1), var(--bg2));
    }
    .wrap { max-width: 1060px; margin: 0 auto; padding: 28px 18px 34px; }
    .hero {
      background: linear-gradient(120deg, #1d4ed8, #4338ca);
      color: #fff;
      border-radius: 18px;
      padding: 20px 22px;
      box-shadow: 0 10px 24px rgba(37, 99, 235, 0.28);
      margin-bottom: 16px;
    }
    .hero h1 { margin: 0 0 6px; font-size: 26px; }
    .hero p { margin: 0; opacity: .95; }
    .grid { display: grid; grid-template-columns: 1fr; gap: 14px; }
    .card {
      background: var(--card);
      border: 1px solid var(--line);
      border-radius: var(--radius);
      padding: 16px;
      box-shadow: 0 8px 20px rgba(15, 23, 42, 0.05);
    }
    .label { font-weight: 700; margin-bottom: 8px; display: block; }
    .hint { color: var(--muted); font-size: 13px; margin-top: 6px; }
    textarea, input[type="text"] {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 10px;
      padding: 11px 12px;
      font-size: 14px;
      outline: none;
      background: #fff;
    }
    textarea { min-height: 240px; resize: vertical; font-size: 15px; }
    input:focus, textarea:focus { border-color: #93c5fd; box-shadow: 0 0 0 3px rgba(59, 130, 246, .12); }
    .row { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
    .drop {
      border: 2px dashed #93c5fd;
      border-radius: 12px;
      background: #f8fbff;
      padding: 14px;
      text-align: center;
    }
    .drop input { display: block; margin: 8px auto 0; }
    .btns { display: flex; gap: 10px; flex-wrap: wrap; margin-top: 10px; }
    button {
      border-radius: 10px;
      border: 1px solid var(--line);
      padding: 10px 14px;
      font-weight: 700;
      background: #fff;
      cursor: pointer;
    }
    .primary {
      background: linear-gradient(120deg, var(--primary), var(--primary2));
      color: #fff;
      border: 0;
    }
    button:disabled { opacity: .65; cursor: not-allowed; }
    .list, .log {
      border: 1px solid var(--line);
      border-radius: 10px;
      background: #fbfdff;
      padding: 10px 12px;
      font-size: 13px;
      min-height: 70px;
      white-space: pre-wrap;
    }
    .status { margin-top: 10px; border-radius: 10px; padding: 10px 12px; font-size: 14px; }
    .ok { background: var(--okbg); color: var(--ok); border: 1px solid #bbf7d0; }
    .warn { background: var(--warnbg); color: var(--warn); border: 1px solid #fdba74; }
    .mono { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; }
    .task-item { border-top: 1px solid #e5edf8; padding: 10px 0; }
    .task-item:first-child { border-top: 0; padding-top: 0; }
    .task-row { display: flex; justify-content: space-between; gap: 10px; align-items: center; }
    .task-meta { color: var(--muted); font-size: 12px; }
    .task-actions { display: flex; gap: 8px; flex-wrap: wrap; }
    .task-actions a { color: #1d4ed8; text-decoration: none; font-weight: 600; }
    .task-actions a:hover { text-decoration: underline; }
    .task-actions button { padding: 6px 10px; font-size: 12px; }
    .upload-actions { display: flex; gap: 8px; justify-content: center; margin-top: 8px; flex-wrap: wrap; }
    .upload-list-item { display: flex; justify-content: space-between; align-items: center; gap: 8px; padding: 6px 0; border-top: 1px dashed #e5edf8; }
    .upload-list-item:first-child { border-top: 0; }
    .mini-btn { padding: 4px 8px; font-size: 12px; }
    @media (max-width: 840px) { .row { grid-template-columns: 1fr; } }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hero">
      <h1>需求文档一键生成测试用例</h1>
      <p>上传需求文件和图片，输入提示词，调用通义千问自动产出 JSON + Excel。</p>
    </div>

    <div class="grid">
      <div class="card">
        <label class="label">1) 需求文件上传</label>
        <div class="drop">
          <div>支持：PDF / Word / Excel / 常见图片</div>
          <input id="reqFiles" type="file" multiple accept="__REQ_ACCEPT__">
          <div class="upload-actions">
            <button id="clearReqFilesBtn" type="button">清空需求文件</button>
          </div>
        </div>
        <div class="hint">格式提示：pdf, doc, docx, xls, xlsx, csv, png, jpg, jpeg, webp, bmp, gif</div>
        <div id="reqFileList" class="list"></div>
      </div>

      <div class="card">
        <label class="label">2) 提示词输入</label>
        <textarea id="promptText" placeholder="请输入测试用例生成提示词。示例：按功能模块拆分，覆盖正向/异常/边界，输出标准 JSON cases 列表。"></textarea>
        <div class="hint">系统会默认注入前缀：你是一名资深测试工程师。</div>
        <div class="upload-actions" style="justify-content:flex-start; margin-top:10px;">
          <label><input id="enablePromptOptimize" type="checkbox" checked> 启用提示词优化（通义千问）</label>
          <label><input id="mergePreviousPrompt" type="checkbox" checked> 合并上一次提示词</label>
        </div>
      </div>

      <div class="card">
        <label class="label">2.1) 优化后提示词预览（自动生成）</label>
        <textarea id="optimizedPromptPreview" readonly placeholder="提交任务后，这里会显示通过通义千问优化后的提示词。"></textarea>
      </div>

      <div class="card row">
        <div>
          <label class="label">3) 用例模板上传（Excel）</label>
          <input id="templateFile" type="file" accept=".xlsx,.xlsm,.xls">
          <div class="upload-actions" style="justify-content:flex-start;">
            <button id="clearTemplateBtn" type="button">清空模板</button>
          </div>
          <div class="hint">格式提示：仅支持 excel，读取第一行作为用例表头</div>
          <div id="templateFileName" class="hint">未选择模板文件</div>
        </div>
        <div>
          <label class="label">模板第一行表头预览</label>
          <div id="templateHeaders" class="list mono">未上传模板，默认使用系统表头</div>
        </div>
      </div>

      <div class="card row">
        <div>
          <label class="label">4) 输出目录</label>
          <input id="outputDir" type="text" value="__DEFAULT_OUTPUT__" placeholder="默认桌面，可改为任意可写路径">
        </div>
        <div>
          <label class="label">输出文件名（可选）</label>
          <input id="outputName" type="text" placeholder="可留空，默认 auto_testcases_时间戳.xlsx">
        </div>
      </div>

      <div class="card">
        <div class="btns">
          <button id="generateBtn" class="primary">7) 生成用例</button>
          <button id="clearBtn">清空</button>
        </div>
        <div id="status" class="status warn">准备就绪，等待输入。</div>
        <div id="log" class="log mono">步骤日志会显示在这里。</div>
      </div>

      <div class="card">
        <label class="label">历史任务（含下载链接）</label>
        <div class="hint">最新任务在最上方，完成后可直接下载 JSON / Excel</div>
        <div id="taskList" class="list mono">暂无历史任务</div>
      </div>
    </div>
  </div>

  <script>
    const reqFiles = document.getElementById("reqFiles");
    const reqFileList = document.getElementById("reqFileList");
    const clearReqFilesBtn = document.getElementById("clearReqFilesBtn");
    const templateFile = document.getElementById("templateFile");
    const clearTemplateBtn = document.getElementById("clearTemplateBtn");
    const templateFileName = document.getElementById("templateFileName");
    const templateHeaders = document.getElementById("templateHeaders");
    const optimizedPromptPreview = document.getElementById("optimizedPromptPreview");
    const enablePromptOptimize = document.getElementById("enablePromptOptimize");
    const mergePreviousPrompt = document.getElementById("mergePreviousPrompt");
    const generateBtn = document.getElementById("generateBtn");
    const clearBtn = document.getElementById("clearBtn");
    const statusBox = document.getElementById("status");
    const logBox = document.getElementById("log");

    let currentTaskId = "";
    let pollTimer = null;
    let reqFileStore = [];
    let templateFileStore = null;
    let lastSubmittedPrompt = "";

    function setStatus(text, ok = false) {
      statusBox.className = "status " + (ok ? "ok" : "warn");
      statusBox.textContent = text;
    }

    function addLog(text) {
      logBox.textContent += "\\n" + text;
      logBox.scrollTop = logBox.scrollHeight;
    }

    function renderReqFiles() {
      if (!reqFileStore.length) {
        reqFileList.textContent = "暂无文件";
        return;
      }
      reqFileList.innerHTML = "";
      reqFileStore.forEach((f, idx) => {
        const row = document.createElement("div");
        row.className = "upload-list-item";
        const left = document.createElement("span");
        left.textContent = `${idx + 1}. ${f.name}`;
        const del = document.createElement("button");
        del.className = "mini-btn";
        del.type = "button";
        del.textContent = "删除";
        del.addEventListener("click", () => {
          reqFileStore.splice(idx, 1);
          renderReqFiles();
        });
        row.appendChild(left);
        row.appendChild(del);
        reqFileList.appendChild(row);
      });
    }

    function clearTemplateState() {
      templateFileStore = null;
      templateFile.value = "";
      templateFileName.textContent = "未选择模板文件";
      templateHeaders.textContent = "未上传模板，默认使用系统表头";
    }

    async function updateTemplateHeaders(fileObj) {
      templateHeaders.textContent = "读取模板中...";
      const fd = new FormData();
      fd.append("template_file", fileObj);
      try {
        const res = await fetch("/api/template-headers", { method: "POST", body: fd });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "读取模板失败");
        templateHeaders.textContent = data.headers.length ? data.headers.join(" | ") : "模板第一行为空";
      } catch (err) {
        templateHeaders.textContent = `读取失败：${err.message}`;
      }
    }

    async function cancelTask(taskId) {
      try {
        const body = new URLSearchParams();
        body.set("task_id", taskId);
        const res = await fetch("/api/task-cancel", {
          method: "POST",
          headers: { "Content-Type": "application/x-www-form-urlencoded;charset=UTF-8" },
          body: body.toString()
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "取消失败");
        addLog(`已请求取消任务: ${taskId}`);
        await refreshTasks();
      } catch (err) {
        addLog("取消失败: " + err.message);
      }
    }

    function renderTasks(tasks) {
      const box = document.getElementById("taskList");
      if (!tasks.length) {
        box.textContent = "暂无历史任务";
        return;
      }
      box.innerHTML = "";
      tasks.forEach((t, idx) => {
        const item = document.createElement("div");
        item.className = "task-item";

        const row = document.createElement("div");
        row.className = "task-row";
        const left = document.createElement("div");
        left.innerHTML = `<strong>${idx + 1}. [${t.status}] ${t.id}</strong><div class="task-meta">创建: ${t.created_at} | 用例数: ${t.case_count || 0}</div>`;

        const actions = document.createElement("div");
        actions.className = "task-actions";
        if (t.status === "done") {
          const excel = document.createElement("a");
          excel.href = `/api/task-file?task_id=${encodeURIComponent(t.id)}&kind=excel`;
          excel.textContent = "下载Excel";
          actions.appendChild(excel);
          const json = document.createElement("a");
          json.href = `/api/task-file?task_id=${encodeURIComponent(t.id)}&kind=json`;
          json.textContent = "下载JSON";
          actions.appendChild(json);
        }
        if (["queued", "running", "cancelling"].includes(t.status)) {
          const btn = document.createElement("button");
          btn.textContent = t.status === "cancelling" ? "取消中" : "取消任务";
          btn.disabled = t.status === "cancelling";
          btn.addEventListener("click", () => cancelTask(t.id));
          actions.appendChild(btn);
        }
        row.appendChild(left);
        row.appendChild(actions);
        item.appendChild(row);

        if (t.error) {
          const err = document.createElement("div");
          err.className = "task-meta";
          err.textContent = "错误: " + t.error;
          item.appendChild(err);
        }
        box.appendChild(item);
      });
    }

    async function refreshTasks() {
      try {
        const res = await fetch("/api/tasks");
        const data = await res.json();
        if (!res.ok) return;
        renderTasks(data.tasks || []);
      } catch (_) {}
    }

    async function pollTask(taskId) {
      try {
        const res = await fetch(`/api/task-status?id=${encodeURIComponent(taskId)}`);
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "查询任务失败");

        logBox.textContent = (data.progress || []).join("\\n");
        if (data.optimized_prompt) {
          optimizedPromptPreview.value = data.optimized_prompt;
        }
        if (data.status === "done") {
          setStatus("生成完成。", true);
          addLog(`Excel下载: /api/task-file?task_id=${taskId}&kind=excel`);
          addLog(`JSON下载: /api/task-file?task_id=${taskId}&kind=json`);
          addLog(`用例数: ${data.case_count || 0}`);
          generateBtn.disabled = false;
          if (pollTimer) clearInterval(pollTimer);
          pollTimer = null;
          await refreshTasks();
        } else if (data.status === "failed") {
          setStatus("任务失败，请查看日志。");
          addLog("失败: " + (data.error || "未知错误"));
          generateBtn.disabled = false;
          if (pollTimer) clearInterval(pollTimer);
          pollTimer = null;
          await refreshTasks();
        } else if (data.status === "cancelled") {
          setStatus("任务已取消。");
          generateBtn.disabled = false;
          if (pollTimer) clearInterval(pollTimer);
          pollTimer = null;
          await refreshTasks();
        } else {
          setStatus(`处理中（${data.status}）：可在下方历史任务查看进度`);
        }
      } catch (err) {
        setStatus("轮询失败，请稍后重试。");
        addLog("轮询错误: " + err.message);
      }
    }

    reqFiles.addEventListener("change", () => {
      if (!reqFiles.files.length) return; // 用户点了取消时保持已选列表不变
      reqFileStore.push(...Array.from(reqFiles.files));
      reqFiles.value = "";
      renderReqFiles();
    });
    renderReqFiles();
    refreshTasks();
    setInterval(refreshTasks, 10000);

    clearReqFilesBtn.addEventListener("click", () => {
      reqFileStore = [];
      reqFiles.value = "";
      renderReqFiles();
    });

    templateFile.addEventListener("change", async () => {
      if (!templateFile.files.length) return; // 点取消时不清空已选模板
      templateFileStore = templateFile.files[0];
      templateFileName.textContent = `已选择：${templateFileStore.name}`;
      await updateTemplateHeaders(templateFileStore);
      templateFile.value = "";
    });

    clearTemplateBtn.addEventListener("click", clearTemplateState);

    clearBtn.addEventListener("click", () => {
      reqFileStore = [];
      reqFiles.value = "";
      clearTemplateState();
      document.getElementById("promptText").value = "";
      document.getElementById("outputName").value = "";
      optimizedPromptPreview.value = "";
      lastSubmittedPrompt = "";
      logBox.textContent = "已清空输入。";
      setStatus("准备就绪，等待输入。");
      renderReqFiles();
    });

    generateBtn.addEventListener("click", async () => {
      const prompt = document.getElementById("promptText").value.trim();
      if (!reqFileStore.length) {
        setStatus("请先上传需求文件。");
        return;
      }
      if (!prompt) {
        setStatus("请先输入提示词。");
        return;
      }

      generateBtn.disabled = true;
      logBox.textContent = "开始处理...";
      setStatus("任务已提交，正在排队/执行...");

      const fd = new FormData();
      for (const f of reqFileStore) fd.append("requirement_files", f);
      if (templateFileStore) fd.append("template_file", templateFileStore);
      fd.append("prompt_text", prompt);
      fd.append("previous_prompt", lastSubmittedPrompt);
      fd.append("enable_prompt_optimize", enablePromptOptimize.checked ? "1" : "0");
      fd.append("merge_previous_prompt", mergePreviousPrompt.checked ? "1" : "0");
      fd.append("output_dir", document.getElementById("outputDir").value.trim());
      fd.append("output_name", document.getElementById("outputName").value.trim());

      try {
        const res = await fetch("/api/generate", { method: "POST", body: fd });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "提交失败");
        currentTaskId = data.task_id;
        lastSubmittedPrompt = prompt;
        addLog(`任务已创建: ${currentTaskId}`);
        await refreshTasks();
        if (pollTimer) clearInterval(pollTimer);
        pollTimer = setInterval(() => pollTask(currentTaskId), 2000);
        pollTask(currentTaskId);
      } catch (err) {
        addLog("失败：" + err.message);
        setStatus("提交失败。");
        generateBtn.disabled = false;
      }
    });
  </script>
</body>
</html>
"""


def read_docx_text(path: Path) -> str:
    try:
        with zipfile.ZipFile(path) as zf:
            with zf.open("word/document.xml") as fp:
                xml_content = fp.read()
    except Exception:
        return ""
    root = ET.fromstring(xml_content)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    texts = [node.text or "" for node in root.findall(".//w:t", ns)]
    return "\n".join([t.strip() for t in texts if t and t.strip()])


def read_excel_text(path: Path, max_rows: int = 200) -> str:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        lines: list[str] = []
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx > max_rows:
                break
            values = [str(v).strip() for v in row if v is not None and str(v).strip()]
            if values:
                lines.append(" | ".join(values))
        wb.close()
        return "\n".join(lines)

    if suffix == ".xls":
        try:
            import xlrd  # type: ignore
        except Exception:
            return "无法解析 .xls：缺少 xlrd 依赖，请转换为 .xlsx 后重试。"
        book = xlrd.open_workbook(str(path))
        sheet = book.sheet_by_index(0)
        lines: list[str] = []
        for r in range(min(sheet.nrows, max_rows)):
            values = [str(sheet.cell_value(r, c)).strip() for c in range(sheet.ncols)]
            values = [v for v in values if v]
            if values:
                lines.append(" | ".join(values))
        return "\n".join(lines)
    return ""


def read_requirement_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix in {".md", ".txt", ".csv"}:
        return path.read_text(encoding="utf-8", errors="ignore")
    if suffix == ".pdf":
        if PdfReader is None:
            return "无法解析 PDF：缺少 pypdf 依赖。"
        reader = PdfReader(str(path))
        pages = [p.extract_text() or "" for p in reader.pages]
        return "\n".join(pages)
    if suffix == ".docx":
        return read_docx_text(path)
    if suffix == ".doc":
        return "无法稳定解析 .doc，请转换为 .docx 后重试。"
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return read_excel_text(path)
    return ""


def read_template_headers(path: Path) -> list[str]:
    suffix = path.suffix.lower()
    if suffix not in {".xlsx", ".xlsm", ".xls"}:
        raise ValueError("模板文件必须是 Excel（.xlsx/.xlsm/.xls）")

    if suffix == ".xls":
        try:
            import xlrd  # type: ignore
        except Exception as exc:  # pragma: no cover
            raise ValueError("读取 .xls 模板需要 xlrd，请改用 .xlsx 或先安装 xlrd") from exc
        sheet = xlrd.open_workbook(str(path)).sheet_by_index(0)
        return [str(sheet.cell_value(0, c)).strip() for c in range(sheet.ncols) if str(sheet.cell_value(0, c)).strip()]

    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
    wb.close()
    return [str(v).strip() for v in first if v is not None and str(v).strip()]


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r"[^\w.\-\u4e00-\u9fff]+", "_", name.strip())
    return cleaned or "upload.bin"


def normalize_output_name(name: str) -> str:
    if not name.strip():
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        return f"auto_testcases_{ts}.xlsx"
    base = sanitize_filename(name)
    if not base.lower().endswith(".xlsx"):
        base += ".xlsx"
    return base


def header_alias_mapping() -> dict[str, str]:
    return {
        "用例编号": "case_id",
        "case_id": "case_id",
        "系统名称": "system_name",
        "功能模块": "module",
        "模块": "module",
        "子模块": "submodule",
        "业务点": "biz_point",
        "角色": "role",
        "测试账号": "test_account",
        "覆盖大区": "region",
        "用例等级": "case_level",
        "前置条件": "precondition",
        "业务规则验证点": "biz_rule_point",
        "测试步骤": "steps",
        "步骤": "steps",
        "预期结果": "expected",
        "测试结果": "test_result",
        "备注": "remark",
    }


def save_excel_with_headers(
    *,
    output_path: Path,
    sheet_name: str,
    headers: list[str],
    rows: list[dict[str, str]],
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(headers)
    alias = header_alias_mapping()
    for row in rows:
        ws.append([str(row.get(alias.get(h, ""), "")) for h in headers])
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def task_snapshot(task: dict[str, Any]) -> dict[str, Any]:
    return {
        "id": task["id"],
        "status": task["status"],
        "created_at": task["created_at"],
        "updated_at": task["updated_at"],
        "progress": list(task.get("progress", [])),
        "error": task.get("error", ""),
        "output_json": task.get("output_json", ""),
        "output_excel": task.get("output_excel", ""),
        "case_count": task.get("case_count", 0),
        "optimized_prompt": task.get("optimized_prompt", ""),
        "final_prompt": task.get("final_prompt", ""),
    }


def create_task() -> str:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    task_id = uuid.uuid4().hex[:12]
    task = {
        "id": task_id,
        "status": "queued",
        "cancel_requested": False,
        "created_at": now,
        "updated_at": now,
        "progress": ["任务已创建"],
        "error": "",
        "output_json": "",
        "output_excel": "",
        "case_count": 0,
        "optimized_prompt": "",
        "final_prompt": "",
    }
    with TASK_LOCK:
        TASKS[task_id] = task
        TASK_ORDER.insert(0, task_id)
        # Keep only latest N tasks in memory.
        if len(TASK_ORDER) > MAX_TASKS:
            for stale in TASK_ORDER[MAX_TASKS:]:
                TASKS.pop(stale, None)
            del TASK_ORDER[MAX_TASKS:]
    return task_id


def update_task(task_id: str, **kwargs: Any) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with TASK_LOCK:
        task = TASKS.get(task_id)
        if not task:
            return
        task.update(kwargs)
        task["updated_at"] = now


def is_cancel_requested(task_id: str) -> bool:
    with TASK_LOCK:
        task = TASKS.get(task_id)
        return bool(task and task.get("cancel_requested"))


def mark_task_cancel_requested(task_id: str) -> bool:
    with TASK_LOCK:
        task = TASKS.get(task_id)
        if not task:
            return False
        if task.get("status") in {"done", "failed", "cancelled"}:
            return False
        task["cancel_requested"] = True
        task["status"] = "cancelling"
        task["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        return True


def cancel_if_requested(task_id: str, stage: str) -> None:
    if not is_cancel_requested(task_id):
        return
    update_task(task_id, status="cancelled", error="")
    append_task_progress(task_id, f"任务已取消（阶段: {stage}）")
    raise SystemExit("任务已取消")


def append_task_progress(task_id: str, message: str) -> None:
    now = datetime.now().strftime("%H:%M:%S")
    with TASK_LOCK:
        task = TASKS.get(task_id)
        if not task:
            return
        task.setdefault("progress", []).append(f"[{now}] {message}")
        task["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def call_text_model(
    *,
    base_url: str,
    api_key: str,
    model: str,
    system_text: str,
    user_text: str,
    temperature: float = 0.2,
    timeout_sec: int = 120,
    retry_on_timeout: int = 1,
) -> str:
    endpoint = base_url.rstrip("/") + "/chat/completions"
    payload = {
        "model": model,
        "temperature": temperature,
        "messages": [
            {"role": "system", "content": system_text},
            {"role": "user", "content": user_text},
        ],
    }
    req = urllib.request.Request(
        endpoint,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        },
        method="POST",
    )

    attempts = max(1, retry_on_timeout + 1)
    body = ""
    last_error: Exception | None = None
    for attempt in range(1, attempts + 1):
        try:
            with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
                body = resp.read().decode("utf-8")
            break
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="ignore")
            last_error = exc
            is_timeout = exc.code == 408 or "RequestTimeOut" in detail or "timeout" in detail.lower()
            if is_timeout and attempt < attempts:
                time.sleep(2)
                continue
            raise SystemExit(f"提示词优化调用失败 HTTP {exc.code}: {detail}") from exc
        except socket.timeout as exc:
            last_error = exc
            if attempt < attempts:
                time.sleep(2)
                continue
            raise SystemExit(f"提示词优化调用超时：{exc}") from exc
        except urllib.error.URLError as exc:
            last_error = exc
            reason_text = str(getattr(exc, "reason", exc))
            if "timeout" in reason_text.lower() and attempt < attempts:
                time.sleep(2)
                continue
            raise SystemExit(f"提示词优化调用失败: {exc}") from exc

    if not body:
        raise SystemExit(f"提示词优化调用失败: {last_error}")

    data = json.loads(body)
    try:
        content = str(data["choices"][0]["message"]["content"]).strip()
    except Exception as exc:  # pragma: no cover
        raise SystemExit(f"提示词优化响应结构异常: {body}") from exc
    return content


def optimize_prompt_with_qwen(
    *,
    current_prompt: str,
    previous_prompt: str,
    llm_cfg: dict[str, Any],
    api_key: str,
) -> str:
    optimizer_cfg = (
        llm_cfg.get("prompt_optimizer", {}) if isinstance(llm_cfg.get("prompt_optimizer", {}), dict) else {}
    )
    enabled = bool(optimizer_cfg.get("enabled", True))
    if not enabled:
        return current_prompt.strip()

    base_url = str(optimizer_cfg.get("base_url", llm_cfg.get("base_url", "https://dashscope.aliyuncs.com/compatible-mode/v1")))
    model = str(optimizer_cfg.get("model", "qwen3.5-plus"))
    system_text = str(
        optimizer_cfg.get(
            "system_prompt",
            "你是测试提示词优化专家。请在不改变用户核心意图的前提下，合并历史与当前提示词，输出更清晰、可执行、结构化的最终提示词文本。只输出最终提示词，不要解释。",
        )
    )
    user_text = (
        "请处理以下提示词：\n"
        f"【上一次提示词】\n{previous_prompt.strip() or '无'}\n\n"
        f"【本次新提示词】\n{current_prompt.strip()}\n\n"
        "要求：\n"
        "1) 如果有上一次提示词，合并其有效约束与本次新增要求；\n"
        "2) 删除冲突、重复和无效表述；\n"
        "3) 输出为最终可直接喂给用例生成模型的一段提示词；\n"
        "4) 不要输出解释，不要加 markdown。"
    )
    optimized = call_text_model(
        base_url=base_url,
        api_key=api_key,
        model=model,
        system_text=system_text,
        user_text=user_text,
        temperature=float(optimizer_cfg.get("temperature", 0.2)),
        timeout_sec=int(optimizer_cfg.get("timeout_sec", 120)),
        retry_on_timeout=int(optimizer_cfg.get("retry_on_timeout", 1)),
    )
    return optimized.strip() or current_prompt.strip()


def ensure_default_prefix(prompt_text: str) -> str:
    text = prompt_text.strip()
    if DEFAULT_PROMPT_PREFIX in text:
        return text
    return f"{DEFAULT_PROMPT_PREFIX}\n{text}" if text else DEFAULT_PROMPT_PREFIX


def parse_form_uploads(
    form: cgi.FieldStorage,
) -> tuple[str, str, bool, bool, str, str, list[tuple[str, bytes]], tuple[str, bytes] | None]:
    prompt_text = (form.getfirst("prompt_text", "") or "").strip()
    previous_prompt = (form.getfirst("previous_prompt", "") or "").strip()
    enable_prompt_optimize = (form.getfirst("enable_prompt_optimize", "1") or "1").strip() != "0"
    merge_previous_prompt = (form.getfirst("merge_previous_prompt", "1") or "1").strip() != "0"
    output_dir_raw = (form.getfirst("output_dir", "") or "").strip()
    output_name = normalize_output_name(form.getfirst("output_name", "") or "")

    files = form["requirement_files"] if "requirement_files" in form else []
    file_fields = files if isinstance(files, list) else [files]
    file_fields = [f for f in file_fields if getattr(f, "filename", "")]

    req_blobs: list[tuple[str, bytes]] = []
    for field in file_fields:
        req_blobs.append((sanitize_filename(field.filename), field.file.read()))

    template_blob = None
    if "template_file" in form and getattr(form["template_file"], "filename", ""):
        template_field = form["template_file"]
        template_blob = (
            sanitize_filename(template_field.filename),
            template_field.file.read(),
        )
    return (
        prompt_text,
        previous_prompt,
        enable_prompt_optimize,
        merge_previous_prompt,
        output_dir_raw,
        output_name,
        req_blobs,
        template_blob,
    )


def run_generation_task(
    *,
    task_id: str,
    prompt_text: str,
    previous_prompt: str,
    enable_prompt_optimize: bool,
    merge_previous_prompt: bool,
    output_dir_raw: str,
    output_name: str,
    req_blobs: list[tuple[str, bytes]],
    template_blob: tuple[str, bytes] | None,
) -> None:
    try:
        update_task(task_id, status="running")
        append_task_progress(task_id, "参数校验完成")
        cancel_if_requested(task_id, "初始化")
        output_dir = Path(output_dir_raw).expanduser().resolve() if output_dir_raw else DEFAULT_OUTPUT_DIR
        output_dir.mkdir(parents=True, exist_ok=True)
        output_excel = output_dir / output_name
        output_json = output_excel.with_suffix(".json")

        config = read_yaml(CONFIG_PATH)
        mapping = read_yaml(MAPPING_PATH)
        llm_cfg = config.get("llm", {}) if isinstance(config.get("llm", {}), dict) else {}
        env_key_name = str(llm_cfg.get("api_key_env", "DASHSCOPE_API_KEY"))
        api_key = resolve_api_key(
            env_key_name=env_key_name,
            root=ROOT,
            llm_cfg=llm_cfg,
            cli_api_key_file="",
        )
        if not api_key:
            raise SystemExit(f"未检测到 API Key，请配置环境变量 {env_key_name}")

        base_prompt = prompt_text
        if enable_prompt_optimize:
            append_task_progress(task_id, "开始优化提示词（通义千问）")
            history_prompt = previous_prompt if merge_previous_prompt else ""
            try:
                optimized_prompt = optimize_prompt_with_qwen(
                    current_prompt=prompt_text,
                    previous_prompt=history_prompt,
                    llm_cfg=llm_cfg,
                    api_key=api_key,
                )
            except SystemExit as exc:
                optimized_prompt = prompt_text
                append_task_progress(task_id, f"提示词优化失败，已回退原提示词：{exc}")
            except Exception as exc:
                optimized_prompt = prompt_text
                append_task_progress(task_id, f"提示词优化失败，已回退原提示词：{exc}")
            base_prompt = optimized_prompt
            append_task_progress(task_id, "提示词优化完成")
        else:
            optimized_prompt = prompt_text
            append_task_progress(task_id, "已关闭提示词优化，直接使用当前提示词")

        final_prompt_input = ensure_default_prefix(base_prompt)
        update_task(task_id, optimized_prompt=optimized_prompt, final_prompt=final_prompt_input)
        append_task_progress(task_id, "默认角色前缀已注入")

        with tempfile.TemporaryDirectory(prefix="req_upload_") as td:
            temp_dir = Path(td)
            docs: list[dict[str, str]] = []
            image_paths: list[Path] = []
            for idx, (filename, blob) in enumerate(req_blobs, start=1):
                path = temp_dir / f"{idx:03d}_{filename}"
                path.write_bytes(blob)
                suffix = path.suffix.lower()
                if suffix not in DOC_EXTS | IMG_EXTS:
                    continue
                if suffix in IMG_EXTS:
                    image_paths.append(path)
                    continue
                text = read_requirement_text(path).strip()
                if text:
                    docs.append({"name": filename, "content": text[:30000]})

            cancel_if_requested(task_id, "文件解析")
            if not docs and not image_paths:
                raise SystemExit("上传文件为空或格式不受支持，请检查文件类型")
            append_task_progress(task_id, "文件解析完成，开始调用通义千问")

            prompt = (
                f"{final_prompt_input}\n\n"
                "请严格按如下 JSON 格式返回：\n"
                '{"cases":[{"module":"模块","submodule":"子模块","scene":"场景","precondition":"前置条件",'
                '"biz_rule_point":"业务规则验证点","steps":["步骤1"],"expected":["预期1"],"priority":"P1","test_type":"功能"}]}\n\n'
                "需求文档:\n"
                f"{json.dumps(docs, ensure_ascii=False)}"
            )
            llm_data = call_llm(
                base_url=str(llm_cfg.get("base_url", "https://dashscope.aliyuncs.com/compatible-mode/v1")),
                api_key=api_key,
                model=str(llm_cfg.get("model", "qwen3-max")),
                prompt=prompt,
                image_paths=image_paths,
                timeout_sec=300,
                retry_on_timeout=1,
            )
            cancel_if_requested(task_id, "模型返回后")
            append_task_progress(task_id, "模型返回完成，准备写出文件")

            defaults = config.get("defaults", {}) if isinstance(config.get("defaults"), dict) else {}
            rows = rows_from_llm_json(llm_data, defaults)

            headers: list[str] = []
            if template_blob:
                template_name, template_bytes = template_blob
                template_path = temp_dir / template_name
                template_path.write_bytes(template_bytes)
                headers = read_template_headers(template_path)
            if not headers:
                fields_order = [str(x) for x in mapping.get("fields_order", [])]
                field_headers = {str(k): str(v) for k, v in mapping.get("field_headers", {}).items()}
                headers = [field_headers[k] for k in fields_order if k in field_headers]

            save_excel_with_headers(
                output_path=output_excel,
                sheet_name=str(config.get("sheet_name", "测试用例")),
                headers=headers,
                rows=rows,
            )
            cancel_if_requested(task_id, "写文件前")
            output_json.write_text(json.dumps(llm_data, ensure_ascii=False, indent=2), encoding="utf-8")

        update_task(
            task_id,
            status="done",
            output_json=str(output_json),
            output_excel=str(output_excel),
            case_count=len(rows),
            error="",
        )
        append_task_progress(task_id, f"任务完成，用例数量: {len(rows)}")
    except SystemExit as exc:
        if "任务已取消" not in str(exc):
            update_task(task_id, status="failed", error=str(exc))
            append_task_progress(task_id, f"任务失败: {exc}")
    except Exception as exc:  # pragma: no cover
        update_task(task_id, status="failed", error=str(exc))
        append_task_progress(task_id, f"任务失败: {exc}")


class Handler(BaseHTTPRequestHandler):
    server_version = "TestcaseWeb/1.0"

    def _send_json(self, status: int, payload: dict[str, Any]) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, html_text: str) -> None:
        body = html_text.encode("utf-8")
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, path: Path) -> None:
        if not path.exists() or not path.is_file():
            self.send_error(HTTPStatus.NOT_FOUND, "File Not Found")
            return
        data = path.read_bytes()
        mime = mimetypes.guess_type(str(path))[0] or "application/octet-stream"
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(data)))
        self.send_header(
            "Content-Disposition",
            f"attachment; filename*=UTF-8''{urllib.parse.quote(path.name)}",
        )
        self.end_headers()
        self.wfile.write(data)

    def _parse_form(self) -> cgi.FieldStorage:
        env = {
            "REQUEST_METHOD": "POST",
            "CONTENT_TYPE": self.headers.get("Content-Type", ""),
            "CONTENT_LENGTH": self.headers.get("Content-Length", "0"),
        }
        return cgi.FieldStorage(fp=self.rfile, headers=self.headers, environ=env, keep_blank_values=True)

    def do_GET(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path in ("/", "/index.html"):
            page = HTML_PAGE.replace("__DEFAULT_OUTPUT__", html.escape(str(DEFAULT_OUTPUT_DIR))).replace(
                "__REQ_ACCEPT__", REQ_ACCEPT
            )
            self._send_html(page)
            return
        if parsed.path == "/api/tasks":
            with TASK_LOCK:
                payload = [task_snapshot(TASKS[task_id]) for task_id in TASK_ORDER if task_id in TASKS]
            self._send_json(200, {"tasks": payload})
            return
        if parsed.path == "/api/task-status":
            task_id = urllib.parse.parse_qs(parsed.query).get("id", [""])[0].strip()
            if not task_id:
                self._send_json(400, {"error": "缺少任务 id"})
                return
            with TASK_LOCK:
                task = TASKS.get(task_id)
            if not task:
                self._send_json(404, {"error": "任务不存在"})
                return
            self._send_json(200, task_snapshot(task))
            return
        if parsed.path == "/api/task-file":
            q = urllib.parse.parse_qs(parsed.query)
            task_id = q.get("task_id", [""])[0].strip()
            kind = q.get("kind", [""])[0].strip()
            if not task_id or kind not in {"excel", "json"}:
                self._send_json(400, {"error": "参数错误"})
                return
            with TASK_LOCK:
                task = TASKS.get(task_id)
            if not task:
                self._send_json(404, {"error": "任务不存在"})
                return
            path_text = task.get("output_excel", "") if kind == "excel" else task.get("output_json", "")
            if not path_text:
                self._send_json(404, {"error": "文件尚未生成"})
                return
            self._send_file(Path(path_text))
            return
        self.send_error(HTTPStatus.NOT_FOUND, "Not Found")

    def do_POST(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlparse(self.path)
        try:
            if parsed.path == "/api/template-headers":
                self.handle_template_headers()
                return
            if parsed.path == "/api/generate":
                self.handle_generate()
                return
            if parsed.path == "/api/task-cancel":
                self.handle_task_cancel()
                return
            self.send_error(HTTPStatus.NOT_FOUND, "Not Found")
        except Exception as exc:  # pragma: no cover
            self._send_json(500, {"error": f"{exc}", "trace": traceback.format_exc(limit=3)})

    def handle_template_headers(self) -> None:
        form = self._parse_form()
        field = form["template_file"] if "template_file" in form else None
        if field is None or not getattr(field, "filename", ""):
            self._send_json(400, {"error": "未上传模板文件"})
            return
        with tempfile.TemporaryDirectory(prefix="template_") as td:
            fp = Path(td) / sanitize_filename(field.filename)
            with fp.open("wb") as f:
                f.write(field.file.read())
            headers = read_template_headers(fp)
        self._send_json(200, {"headers": headers})

    def handle_generate(self) -> None:
        form = self._parse_form()
        (
            prompt_text,
            previous_prompt,
            enable_prompt_optimize,
            merge_previous_prompt,
            output_dir_raw,
            output_name,
            req_blobs,
            template_blob,
        ) = parse_form_uploads(form)
        if not prompt_text:
            self._send_json(400, {"error": "提示词不能为空"})
            return
        if not req_blobs:
            self._send_json(400, {"error": "请上传至少一个需求文件"})
            return

        task_id = create_task()
        worker = threading.Thread(
            target=run_generation_task,
            kwargs={
                "task_id": task_id,
                "prompt_text": prompt_text,
                "previous_prompt": previous_prompt,
                "enable_prompt_optimize": enable_prompt_optimize,
                "merge_previous_prompt": merge_previous_prompt,
                "output_dir_raw": output_dir_raw,
                "output_name": output_name,
                "req_blobs": req_blobs,
                "template_blob": template_blob,
            },
            daemon=True,
        )
        worker.start()
        self._send_json(200, {"task_id": task_id, "status": "queued"})

    def handle_task_cancel(self) -> None:
        form = self._parse_form()
        task_id = (form.getfirst("task_id", "") or "").strip()
        if not task_id:
            self._send_json(400, {"error": "缺少 task_id"})
            return
        ok = mark_task_cancel_requested(task_id)
        if not ok:
            self._send_json(400, {"error": "任务不存在或已结束，无法取消"})
            return
        append_task_progress(task_id, "已收到取消请求")
        self._send_json(200, {"task_id": task_id, "status": "cancelling"})


def main() -> None:
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"Web 面板已启动: http://{HOST}:{PORT}")
    print("按 Ctrl+C 停止服务")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
