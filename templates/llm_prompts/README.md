# LLM Prompts

这里保存当前项目实际使用中的大模型提示词模板，便于后续按场景直接复用或单独维护。

## 说明

- 这些文件是当前 `scripts/generate_testcases_with_llm.py` 的实际提示词来源。
- 本次整理仅做“外置保存与分类”，不修改原有提示词语义。
- 模板中的占位符：
  - `{{RULES_TEXT}}`：运行时注入 `rules/generic_testcase_rules.md`
  - `{{REQUIREMENTS_DOCS_JSON}}`：运行时注入需求文档 JSON

## 场景对应关系

- `filters.prompt.txt`
  - 对应 `--usecase filters`
  - 用于筛选项/基础通用生成

- `list_quality.prompt.txt`
  - 对应 `--usecase list_quality`
  - 用于列表页、原子项显示、特殊考核逻辑

- `export_file_info.prompt.txt`
  - 对应 `--usecase export_file_info`
  - 用于导出报表内容与列表页对照

- `detail_page.prompt.txt`
  - 对应 `--usecase detail_page`
  - 用于详情页三大块功能验证

- `email_report.prompt.txt`
  - 对应 `--usecase email_report`
  - 用于员工邮件报表场景

- `l2l3_rules/l2l3_page_function.prompt.txt`
  - 对应 `--usecase l2l3_page_function`
  - 用于 L2L3 分车型页面功能

- `l2l3_rules/l2l3_export_report.prompt.txt`
  - 对应 `--usecase l2l3_export_report`
  - 用于 L2L3 分车型报表导出

- `l2l3_rules/l2l3_agg.prompt.txt`
  - 对应 `--usecase l2l3_agg`（推荐），并与 `l2l3_agg_page_function`、`l2l3_agg_export_report` 共用
  - 用于 L2L3 车型聚合（统一提示词，侧重补充测试点）

- `new_energy_rules/new_energy_ai_badge.prompt.txt`
  - 对应 `--usecase new_energy_ai_badge`
  - 用于新能源展厅数据进 AI 铭牌（卫星店口径）

## 调用方式

```bash
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase filters
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase list_quality
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase export_file_info
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase detail_page
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase email_report
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase l2l3_page_function
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase l2l3_export_report
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase l2l3_agg
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase l2l3_agg_page_function
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase l2l3_agg_export_report
.venv/bin/python scripts/generate_testcases_with_llm.py --usecase new_energy_ai_badge
```

## 补充

- `templates/filter-testcase-generation.skill.md` 是筛选项场景的可见版 skill 摘要。
- `.cursor/skills/filter-testcase-generation/SKILL.md` 是 Cursor 实际 skill 文件。
- 如果后面你还要继续拆更多场景，直接在这里新增对应 prompt 文件即可。
