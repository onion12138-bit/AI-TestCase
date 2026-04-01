# scripts 目录说明

本目录按“生成用例”与“Excel 转 CSV”两类脚本组织。

## 一、生成测试用例

- `generate_testcases.py`
  - 规则驱动（非 LLM）生成器。
  - 读取 `requirements/local/`（或配置中的 `input_dir`）文档 + `rules/generic_testcase_rules.md`，输出 Excel。
  - 适合对稳定格式需求做批量、可重复生成。

- `generate_testcases_with_llm.py`
  - LLM 生成器（通义兼容接口）。
  - 读取提示词模板、需求文档和可选图片，输出 JSON + Excel。
  - 支持多 `--usecase` 场景与对应规范化后处理逻辑。

- `testcase_web_app.py`
  - 本地 Web 面板（`http://127.0.0.1:8788`）。
  - 支持文件上传、提示词输入、模板表头读取、异步任务、历史下载、取消任务。
  - 底层复用 `generate_testcases_with_llm.py` 的 `call_llm` 与行映射逻辑。

## 二、Excel 合并转 CSV

- `excel_to_csv_merge.py`
  - 核心合并逻辑（读多个 Excel，按规则产出一个 CSV）。
  - GUI/Web/Native 版本都依赖这个核心模块。

- `excel_to_csv_gui.py`
  - Tk 桌面版面板。

- `excel_to_csv_web.py`
  - 本地 Web 面板（默认 `http://127.0.0.1:8765`）。

- `excel_to_csv_native.py`
  - macOS 原生选择器版本（`osascript`）。

## 三、选择建议

- 需要“上传即生成用例”与可视化任务管理：用 `testcase_web_app.py`
- 需要按固定场景批量跑提示词模板：用 `generate_testcases_with_llm.py`
- 不走 LLM、强调稳定可重复：用 `generate_testcases.py`
- 仅做现有 Excel 用例合并到 CSV：用 `excel_to_csv_merge.py` 或 GUI/Web 封装
