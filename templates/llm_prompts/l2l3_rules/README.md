# L2L3 Rules Prompts

这里单独存放 `L2L3` 场景的提示词，不与其他通用场景混放。

## 文件说明

- `l2l3_page_function.prompt.txt`
  - 对应 `--usecase l2l3_page_function`
  - 用于生成 `L2L3 分车型页面功能` 用例

- `l2l3_export_report.prompt.txt`
  - 对应 `--usecase l2l3_export_report`
  - 用于生成 `L2L3 分车型报表导出` 用例

- `l2l3_agg.prompt.txt`（**车型聚合统一模板**）
  - 对应 `--usecase l2l3_agg`（推荐）
  - 与 `--usecase l2l3_agg_page_function`、`--usecase l2l3_agg_export_report` **共用同一文件**，避免维护两份提示词
  - 当前模板侧重需求文档中的 **「补充测试点」五项**，不要求模型重复展开下载中心、三种文件名、跨季度全文等通用项

## 对应需求摘要

- `requirements/local/L2L3_分车型页面功能.md`
- `requirements/local/L2L3_分车型报表导出.md`
- `requirements/local/L2L3_车型聚合页面功能.md`
- `requirements/local/L2L3_车型聚合报表导出.md`（含「补充测试点」，生成聚合补充用例时优先用此文件）

## 推荐调用方式

### 分车型（与过去一致）

```bash
.venv/bin/python scripts/generate_testcases_with_llm.py \
  --usecase l2l3_page_function \
  --input-paths "requirements/local/L2L3_分车型页面功能.md" \
  --output-json output/runtime/l2l3_page_function.json \
  --output-excel output/runtime/l2l3_page_function.xlsx
```

### 车型聚合 — 统一提示词（侧重补充测试点）

```bash
.venv/bin/python scripts/generate_testcases_with_llm.py \
  --usecase l2l3_agg \
  --input-paths "requirements/local/L2L3_车型聚合报表导出.md" \
  --output-json output/runtime/l2l3_agg.json \
  --output-excel output/runtime/l2l3_agg.xlsx
```

`--usecase l2l3_agg_export_report` 与 `l2l3_agg_page_function` 与上式等价（同一 `l2l3_agg.prompt.txt`）。

## 说明

- 分车型仍保持「页面功能」与「报表导出」两次调用，降低单次上下文过长风险。
- 车型聚合若只关心补充测试点，**一次** `--usecase l2l3_agg` + `L2L3_车型聚合报表导出.md` 即可。
