# AI-TestCase

需求与资料自动转结构化测试用例（LLM + 本地 Web / 命令行）。

## 项目总览

本仓库用于把需求资料（文本、PDF、图片等）转换为结构化测试用例，支持命令行与本地 Web 面板两种方式。

## 目录结构

- `config/`：项目配置与字段映射
- `requirements/README.md`：需求写法说明
- `requirements/templates/`：可提交的 Markdown 模板（无公司资料）
- `requirements/local/`：本机需求与附件（**不入库**，见 `.gitignore`）
- `rules/`：通用测试规则
- `templates/`：LLM 提示词与需求模板
- `scripts/`：核心脚本与本地工具
- `output/examples/`：示例输出（交接与演示）
- `output/runtime/`：日常运行输出（可定期清理）

## 推荐入口

- **LLM 命令行生成**：`scripts/generate_testcases_with_llm.py`
- **需求上传 Web 面板**：`scripts/testcase_web_app.py`
- **规则生成（非 LLM）**：`scripts/generate_testcases.py`
- **Excel 合并转 CSV**：`scripts/excel_to_csv_merge.py` 及其 GUI/Web/Native 封装

## 快速启动

### 1) Web 方式（推荐）

```bash
python3 scripts/testcase_web_app.py
```

浏览器访问：`http://127.0.0.1:8788`

也可双击启动器：`启动需求转用例Web面板.command`

说明：
- 每次提交默认会注入前缀：`你是一名资深测试工程师。`
- 支持基于“上一次提示词 + 本次新提示词”自动优化（默认调用 `qwen3.5-plus`），优化结果会在 Web 页面展示。
- 支持开关：可关闭“提示词优化”，也可关闭“合并上一次提示词”。

### 2) 命令行方式

```bash
python3 scripts/generate_testcases_with_llm.py --usecase new_energy_ai_badge \
  --input-paths "requirements/local/新能源_AI铭牌_需求摘要.md" "requirements/local/新能源.pdf" \
  --image-paths "requirements/local/新能源展厅门店数据进 AI 铭牌系统测试思路.png" \
  --output-json output/runtime/new_energy_ai_badge.json \
  --output-excel output/runtime/new_energy_ai_badge.xlsx
```

## 配置说明

- LLM 配置：`config/testcase_config.yaml`（`llm.base_url`、`llm.model`、`llm.api_key_env`）
- 提示词优化器：`llm.prompt_optimizer`（`enabled`、`model`、`temperature`、`timeout_sec` 等）
- 字段映射：`config/field_mapping.yaml`（列顺序、列名、字段映射）
- 默认从环境变量读取 Key（当前为 `DASHSCOPE_API_KEY`）

## 文档索引

- 需求写法：`requirements/README.md`
- 提示词说明：`templates/llm_prompts/README.md`
- 脚本说明：`scripts/README.md`
- 项目结构说明（中文）：`项目结构说明.txt`

## 启动器清单（已精简）

- `启动需求转用例Web面板.command`：需求上传转用例（Web）
- `启动Excel转CSV面板_v2.command`：Excel 合并转 CSV（GUI）
- `启动Excel转CSV原生版.command`：Excel 合并转 CSV（macOS 原生）

## 输出目录约定

- 日常运行输出：`output/runtime/`
- 交接/演示样例：`output/examples/`
- 当前已提供样例：`output/examples/new_energy_ai_badge.json`、`output/examples/new_energy_ai_badge.xlsx`
