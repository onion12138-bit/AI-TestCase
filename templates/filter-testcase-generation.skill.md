# Filter Testcase Generation (Visible Copy)

This is a visible copy for easy maintenance in non-hidden folders.

The active Cursor Skill file is:

- `.cursor/skills/filter-testcase-generation/SKILL.md`

## Purpose

Generate atomic filter test cases from requirement PDF/UI screenshots with:

- strict tab separation (`接待能力质检` / `试驾能力质检`)
- one-function-per-case
- one-pass missing-item backfill
- fixed output order by tab and case type

## Rules

1. Each filter field is one test case.
2. Tabs are fully separated.
3. `remark` remains empty.
4. No nested numbering like `1.1.`.

## Order

1. All `接待能力质检` cases
2. All `试驾能力质检` cases

Inside each tab:

1. filter-field cases
2. query-button case
3. export-button case
4. reset-button case

## Run

```bash
.venv/bin/python scripts/generate_testcases_with_llm.py \
  --pdf-filters-only \
  --image-paths "<接待截图路径>" "<试驾截图路径>" \
  --output-json output/runtime/testcases_llm_pdf_filters_with_images.json \
  --output-excel output/runtime/testcases_llm_pdf_filters_with_images.xlsx
```
