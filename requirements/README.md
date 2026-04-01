# 需求文档写法说明

## 目录约定（Git 与本地）

| 路径 | 是否提交 Git | 用途 |
|------|----------------|------|
| `requirements/templates/` | **是** | 公开 Markdown 模板与写法示例（无公司机密） |
| `requirements/local/` | **否**（`.gitignore`） | 你的 PRD、摘要、截图、PDF 等公司资料 |
| 本文件 `README.md` | **是** | 使用说明 |

**默认扫描目录**：`config/testcase_config.yaml` 中 `input_dir` 为 `requirements/local`。  
命令行不传 `--input-paths` 时，会在 `local/` 下查找 `.md` / `.pdf`。

### 日常使用

1. 复制 `templates/REQ_示例骨架.md` 到 `local/`，按模块改名（如 `REQ_登录_简述.md`）并填写。
2. 图片建议放在 `local/images/`，在 Markdown 里用相对路径引用：

```markdown
![登录页原型](images/login.png)
```

3. 大文件（PDF、脑图导出 PNG 等）放在 `local/` 根目录或子目录即可；生成时用 `--input-paths` / `--image-paths` 指向本机路径。

---

## 建议需求结构（Markdown）

```markdown
# 需求标题

## 背景
...

## 功能范围
...

## 业务规则
- 规则1
- 规则2

## 正常流程
1. ...
2. ...

## 异常流程
- ...

## 边界条件
- ...

## 非功能要求
<!-- 暂不启用性能与安全用例，先注释保留 -->
<!-- - 性能: ... -->
<!-- - 安全: ... -->
```

命名建议：`REQ_模块名_简述.md`

### 新能源 · AI 铭牌（卫星店口径）

- 将摘要、PRD、脑图导出图等放在 **`requirements/local/`**（不入库）。
- 在 Cursor 中修改 `templates/llm_prompts/` 下新能源相关提示词后，Agent 会按 `.cursor/rules/llm-prompt-then-generate.mdc` **自动**调用通义千问生成 `output/runtime/new_energy_ai_badge.json` / `.xlsx`（无需再手动下「跑模型」命令）。

图片写法说明：

- 脚本会记录图片文件名与说明文本；若环境安装了 OCR 依赖（`pillow` + `pytesseract`），会额外提取图片中的文字用于补充用例信息。

---

## 大模型分析流程（JSON + Excel）

1) 读取 `requirements/local` 中 `.md/.pdf` 需求（或通过 `--input-paths` 指定）  
2) 调用大模型分析并生成用例 JSON  
3) 按字段映射输出 Excel  

脚本：`scripts/generate_testcases_with_llm.py`

### 首次使用（Key 可先留空）

```bash
python3 scripts/generate_testcases_with_llm.py --dry-run
```

- 会生成：
  - `output/runtime/llm_request_preview.json`
  - `output/runtime/testcases_llm.json`（模板数据）

### 配好 Key 后正式生成（通义千问）

```bash
export DASHSCOPE_API_KEY=你的key
python3 scripts/generate_testcases_with_llm.py
```

> 配置来自 `config/testcase_config.yaml` 的 `llm.api_key_env`，当前默认读取 `DASHSCOPE_API_KEY`。  
> 如果你把 Key 配在 `~/.zshrc`，交互式终端可直接使用，但自动化子进程不一定会自动 `source ~/.zshrc`。  
> 为避免这类差异，建议优先使用项目根 `.env`（参考 `.env.example`）或 `llm.api_key_file` / `--api-key-file`。  
> 若模型偶发超时，可通过 `--llm-timeout 360 --llm-timeout-retries 1` 让脚本在超时后自动再触发一次。

- 默认输出：
  - `output/runtime/testcases_llm.json`
  - `output/runtime/testcases_llm.xlsx`

## 输出目录约定（建议）

- `output/examples/`：示例输出（用于演示、交接、回归对照）
- `output/runtime/`：日常运行与临时调试输出（可定期清理）

## Web 面板（上传即生成）

脚本：`scripts/testcase_web_app.py`

```bash
python3 scripts/testcase_web_app.py
```

或直接双击项目根目录启动器：`启动需求转用例Web面板.command`

打开浏览器访问：`http://127.0.0.1:8788`

面板支持：

- 需求文件上传（`pdf/doc/docx/xls/xlsx/csv/txt/md` + 常见图片）
- 自定义提示词输入
- 上传用例模板（Excel），自动读取第一行作为输出表头
- 输出目录自定义（默认桌面）
- 点击「生成用例」后调用通义千问输出 JSON + Excel
- 异步任务队列（长耗时请求不阻塞页面，自动轮询进度）
- 历史任务列表（展示状态、用例数，并提供 JSON/Excel 下载链接）
- 运行中任务支持「取消任务」按钮（状态会进入 `cancelling/cancelled`）
- 默认自动注入角色前缀：`你是一名资深测试工程师。`
- 支持“第二次提示词”结合“上一次提示词”自动优化（调用通义千问，默认 `qwen3.5-plus`），并在页面展示优化后的提示词
- 支持开关：可关闭“提示词优化”，也可关闭“合并上一次提示词”
