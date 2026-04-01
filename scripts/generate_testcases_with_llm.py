#!/usr/bin/env python3
"""基于大模型分析需求，输出 JSON 与 Excel 测试用例。"""

from __future__ import annotations

import argparse
import base64
import json
import mimetypes
import os
import re
import socket
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any

from openpyxl import Workbook

try:
    import yaml  # type: ignore
except Exception as exc:  # pragma: no cover
    raise SystemExit(
        "缺少依赖 PyYAML，请先安装: python3 -m pip install pyyaml openpyxl"
    ) from exc


def read_yaml(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise SystemExit(f"文件不存在: {path}")
    with path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def load_simple_env_file(path: Path) -> dict[str, str]:
    if not path.is_file():
        return {}

    loaded: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip("'").strip('"')
        if key:
            loaded[key] = value
    return loaded


def resolve_api_key(
    *,
    env_key_name: str,
    root: Path,
    llm_cfg: dict[str, Any],
    cli_api_key_file: str,
) -> str:
    # 优先级：系统环境变量 > 项目根 .env > 配置文件中的本地 key 文件 > CLI 指定 key 文件
    api_key = os.getenv(env_key_name, "").strip()
    if api_key:
        return api_key

    env_values = load_simple_env_file(root / ".env")
    api_key = str(env_values.get(env_key_name, "")).strip()
    if api_key:
        return api_key

    config_key_file = str(llm_cfg.get("api_key_file", "")).strip()
    if config_key_file:
        config_key_path = Path(config_key_file).expanduser()
        if not config_key_path.is_absolute():
            config_key_path = (root / config_key_path).resolve()
        if config_key_path.is_file():
            lines = [line.strip() for line in config_key_path.read_text(encoding="utf-8").splitlines()]
            return next((line for line in lines if line), "")

    if cli_api_key_file.strip():
        key_path = Path(cli_api_key_file.strip()).expanduser().resolve()
        if key_path.is_file():
            lines = [line.strip() for line in key_path.read_text(encoding="utf-8").splitlines()]
            return next((line for line in lines if line), "")
        raise SystemExit(f"API Key 文件不存在: {key_path}")

    return ""


def read_text_requirement(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".md":
        return path.read_text(encoding="utf-8")
    if suffix == ".pdf":
        try:
            from pypdf import PdfReader  # type: ignore
        except Exception as exc:
            raise SystemExit(
                "检测到 PDF 需求文件，但缺少依赖 pypdf，请先安装: python3 -m pip install pypdf"
            ) from exc
        reader = PdfReader(str(path))
        pages = [page.extract_text() or "" for page in reader.pages]
        return "\n".join(pages)
    return ""


def extract_pdf_filter_lines(text: str) -> str:
    """提取 PDF 中与筛选/查询条件相关的文本片段。"""
    keyword_pattern = re.compile(
        r"(筛选|查询|范围|客流类型|意向车型|试驾车型|评分状态|到店|XC70|录音|超时|状态|条件)"
    )
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    picked: list[str] = []
    for line in lines:
        if keyword_pattern.search(line):
            clean = re.sub(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]", "", line).strip()
            if clean and clean not in picked:
                picked.append(clean)
    if not picked:
        return "未提取到明确筛选项，请按文档中的查询条件生成基础筛选类用例。"
    return "\n".join(picked[:80])


def load_requirements_from_paths(paths: list[Path]) -> list[dict[str, str]]:
    if not paths:
        raise SystemExit("未传入需求文件路径。")

    docs: list[dict[str, str]] = []
    for file_path in paths:
        if not file_path.exists():
            raise SystemExit(f"需求文件不存在: {file_path}")
        if file_path.suffix.lower() not in {".md", ".pdf"}:
            raise SystemExit(f"暂不支持的需求文件类型: {file_path}")
        content = read_text_requirement(file_path).strip()
        if not content:
            continue
        docs.append({"name": file_path.name, "content": content[:30000]})

    if not docs:
        joined = ", ".join([str(p) for p in paths])
        raise SystemExit(f"指定需求文件均为空，无法分析: {joined}")
    return docs


def load_requirements(input_dir: Path) -> list[dict[str, str]]:
    md_files = sorted(input_dir.glob("*.md"))
    md_files = [f for f in md_files if f.name.lower() != "readme.md"]
    pdf_files = sorted(input_dir.glob("*.pdf"))
    req_files = md_files + pdf_files
    if not req_files:
        raise SystemExit(f"未找到需求文件（.md/.pdf）: {input_dir}")
    return load_requirements_from_paths(req_files)


def load_requirements_for_pdf_filters(input_dir: Path) -> list[dict[str, str]]:
    """仅加载 PDF，并提取筛选项给大模型。"""
    pdf_files = sorted(input_dir.glob("*.pdf"))
    if not pdf_files:
        raise SystemExit(f"未找到 PDF 需求文件: {input_dir}")
    docs: list[dict[str, str]] = []
    for file_path in pdf_files:
        content = read_text_requirement(file_path).strip()
        if not content:
            continue
        docs.append({"name": file_path.name, "content": extract_pdf_filter_lines(content)})
    if not docs:
        raise SystemExit(f"PDF 文本为空，无法提取筛选项: {input_dir}")
    return docs


def load_requirements_for_pdf_filters_from_paths(paths: list[Path]) -> list[dict[str, str]]:
    pdf_files = [p for p in paths if p.suffix.lower() == ".pdf"]
    if not pdf_files:
        raise SystemExit("启用 --pdf-filters-only 时，至少需要传入一个 PDF 文件。")

    docs: list[dict[str, str]] = []
    for file_path in pdf_files:
        if not file_path.exists():
            raise SystemExit(f"PDF 需求文件不存在: {file_path}")
        content = read_text_requirement(file_path).strip()
        if not content:
            continue
        docs.append({"name": file_path.name, "content": extract_pdf_filter_lines(content)})

    if not docs:
        joined = ", ".join([str(p) for p in pdf_files])
        raise SystemExit(f"PDF 文本为空，无法提取筛选项: {joined}")
    return docs


def sanitize_excel_text(value: str) -> str:
    return re.sub(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]", "", value)


PROMPT_TEMPLATE_DIR = Path(__file__).resolve().parent.parent / "templates" / "llm_prompts"
PROMPT_TEMPLATE_FILES = {
    "filters": "filters.prompt.txt",
    "list_quality": "list_quality.prompt.txt",
    "export_file_info": "export_file_info.prompt.txt",
    "detail_page": "detail_page.prompt.txt",
    "email_report": "email_report.prompt.txt",
    "l2l3_page_function": "l2l3_rules/l2l3_page_function.prompt.txt",
    "l2l3_export_report": "l2l3_rules/l2l3_export_report.prompt.txt",
    "l2l3_agg": "l2l3_rules/l2l3_agg.prompt.txt",
    "l2l3_agg_page_function": "l2l3_rules/l2l3_agg.prompt.txt",
    "l2l3_agg_export_report": "l2l3_rules/l2l3_agg.prompt.txt",
    "new_energy_ai_badge": "new_energy_rules/new_energy_ai_badge.prompt.txt",
}


def render_prompt_template(
    template_key: str,
    requirements_docs: list[dict[str, str]],
    rules_text: str,
) -> str:
    template_name = PROMPT_TEMPLATE_FILES[template_key]
    template_path = PROMPT_TEMPLATE_DIR / template_name
    if not template_path.exists():
        raise SystemExit(f"提示词模板不存在: {template_path}")

    return (
        template_path.read_text(encoding="utf-8")
        .replace("{{RULES_TEXT}}", rules_text)
        .replace(
            "{{REQUIREMENTS_DOCS_JSON}}",
            json.dumps(requirements_docs, ensure_ascii=False),
        )
    )


def build_prompt(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("filters", requirements_docs, rules_text)


def build_prompt_list_quality(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("list_quality", requirements_docs, rules_text)


def build_prompt_export_file_info(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("export_file_info", requirements_docs, rules_text)


def build_prompt_detail_page(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("detail_page", requirements_docs, rules_text)


def build_prompt_email_report(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("email_report", requirements_docs, rules_text)


def build_prompt_l2l3_page_function(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("l2l3_page_function", requirements_docs, rules_text)


def build_prompt_l2l3_export_report(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("l2l3_export_report", requirements_docs, rules_text)


def build_prompt_l2l3_agg(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("l2l3_agg", requirements_docs, rules_text)


def build_prompt_l2l3_agg_page_function(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return build_prompt_l2l3_agg(requirements_docs, rules_text)


def build_prompt_l2l3_agg_export_report(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return build_prompt_l2l3_agg(requirements_docs, rules_text)


def build_prompt_new_energy_ai_badge(requirements_docs: list[dict[str, str]], rules_text: str) -> str:
    return render_prompt_template("new_energy_ai_badge", requirements_docs, rules_text)


def _normalize_l2l3_quarter_precondition(pre: str) -> str:
    return (
        pre.replace("时间范围为2026年Q1（如2026-01-01至2026-03-31）", "时间范围为同一季度内有效日期（如2026-01-01至2026-03-31）")
        .replace("时间范围为2026年Q1，", "时间范围为同一季度内有效日期，")
        .replace("时间范围为2026年Q1", "时间范围为同一季度内有效日期")
    )


def normalize_list_quality_cases_once(llm_data: dict[str, Any]) -> dict[str, Any]:
    """收敛 list_quality 结果：Tab 子模块、特殊逻辑归位、三类场景拆分。"""
    cases = llm_data.get("cases")
    if not isinstance(cases, list):
        return llm_data

    special_markers = [
        "再次到店不参与P1",
        "接待能力-再次到店不参与P1",
        "接待能力-不考核P5",
        "接待能力-内容涉及商谈成交考核P6",
        "接待能力-内容涉及交车不考核P7",
        "试驾能力-仅考核P5",
    ]
    expanded_cases: list[dict[str, Any]] = []
    for case in cases:
        if not isinstance(case, dict):
            continue
        scene = str(case.get("scene", ""))
        rule = str(case.get("biz_rule_point", ""))
        pre = str(case.get("precondition", ""))
        steps = case.get("steps", [])
        steps_text = " ".join([str(x) for x in steps]) if isinstance(steps, list) else str(steps)
        combined = f"{scene}{rule}{pre}{steps_text}"

        # 1) 子模块只保留接待/试驾
        submodule = str(case.get("submodule", ""))
        sub_norm = normalize_label(submodule + combined)
        if "接待能力质检列表页" in combined or "接待能力质检" in scene or "接待能力" in rule:
            case["submodule"] = "接待能力质检"
        elif "试驾能力质检列表页" in combined or "试驾能力质检" in scene or "试驾能力" in rule:
            case["submodule"] = "试驾能力质检"
        elif "试驾" in sub_norm:
            case["submodule"] = "试驾能力质检"
        else:
            case["submodule"] = "接待能力质检"

        # 2) 特殊逻辑从前置条件移到业务规则验证点
        for marker in special_markers:
            if marker in pre and marker not in rule:
                case["biz_rule_point"] = f"{rule}；{marker}" if rule else marker
                pre = pre.replace(marker, "").replace("；；", "；").strip("； ").strip()
        case["precondition"] = pre if pre else "车型XC70|到店|完成质检"

        # 3) “仅交车|试驾|商谈价格”强制拆三条
        merge_hit = (
            "仅交车/试驾/商谈价格" in combined
            or "仅交车|试驾|商谈价格" in combined
            or ("交车" in combined and "试驾" in combined and "商谈价格" in combined and "不考核P2P3P4" in combined)
        )
        if merge_hit:
            for label in ["仅交车不考核P2P3P4", "仅试驾不考核P2P3P4", "仅商谈价格不考核P2P3P4"]:
                cloned = dict(case)
                cloned["scene"] = f"接待能力质检-{label}"
                cloned["submodule"] = "接待能力质检"
                cloned["biz_rule_point"] = f"接待能力-{label}"
                expanded_cases.append(cloned)
            continue

        expanded_cases.append(case)

    def has_rule(text: str) -> bool:
        for c in expanded_cases:
            if not isinstance(c, dict):
                continue
            if text in str(c.get("biz_rule_point", "")):
                return True
        return False

    def make_special_case(rule_text: str) -> dict[str, Any]:
        return {
            "module": "明检列表",
            "submodule": "接待能力质检",
            "scene": rule_text,
            "precondition": "车型XC70|到店|完成质检",
            "biz_rule_point": f"接待能力-{rule_text}",
            "steps": ["进入接待能力质检列表页", f"查看对应环节列是否按规则展示"],
            "expected": ["与规则一致的环节显示为考核结果", "不参与考核的环节显示为-"],
            "priority": "P1",
            "test_type": "功能",
        }

    # 4) 三个“仅XXX不考核P2P3P4”若缺失则补齐
    for label in ["仅交车不考核P2P3P4", "仅试驾不考核P2P3P4", "仅商谈价格不考核P2P3P4"]:
        key = f"接待能力-{label}"
        if not has_rule(key):
            expanded_cases.append(make_special_case(label))

    # 5) 再次到店规则文案与步骤收敛
    for c in expanded_cases:
        if not isinstance(c, dict):
            continue
        if "再次到店" in str(c.get("scene", "")) or "再次到店" in str(c.get("biz_rule_point", "")):
            c["submodule"] = "接待能力质检"
            c["precondition"] = "车型XC70|到店|完成质检"
            c["biz_rule_point"] = "接待能力-再次到店不参与P1"
            c["steps"] = ["进入接待能力质检列表页", "查看P1列"]
            c["expected"] = ["再次到店客流P1显示-", "P1原子项不参与考核"]

    llm_data["cases"] = expanded_cases
    return llm_data


def split_compound_tag_assertions_once(llm_data: dict[str, Any]) -> dict[str, Any]:
    """把 '=1有得分✅ / =1无得分❌ / =0显示-' 复合断言拆成三条原子用例（一次）。"""
    cases = llm_data.get("cases")
    if not isinstance(cases, list):
        return llm_data

    new_cases: list[dict[str, Any]] = []
    for case in cases:
        if not isinstance(case, dict):
            continue
        rule_text = str(case.get("biz_rule_point", ""))
        scene_text = str(case.get("scene", ""))
        text = f"{scene_text} {rule_text}"
        has_combo = (
            "有得分" in text
            and "无得分" in text
            and ("=0" in text or "标签=0" in text or "显示-" in text or "显示—" in text)
        )
        if not has_combo:
            new_cases.append(case)
            continue

        base_scene = scene_text or "环节标签显示规则验证"
        base_pre = str(case.get("precondition", "车型XC70|到店|完成质检"))
        base_sub = str(case.get("submodule", "接待能力质检"))
        base_module = str(case.get("module", "明检列表"))
        base_prio = str(case.get("priority", "P1"))
        base_type = str(case.get("test_type", "功能"))

        variants = [
            ("标签=1且有得分显示✅", "环节标签=1且有得分，显示✅", "查看目标环节列", "该环节显示✅"),
            ("标签=1且无得分显示❌", "环节标签=1且无得分，显示❌", "查看目标环节列", "该环节显示❌"),
            ("标签=0显示-", "环节标签=0，显示-", "查看目标环节列", "该环节显示-"),
        ]
        for suffix, rule, step2, exp2 in variants:
            new_cases.append(
                {
                    "module": base_module,
                    "submodule": base_sub,
                    "scene": f"{base_scene}-{suffix}",
                    "precondition": base_pre,
                    "biz_rule_point": rule,
                    "steps": ["进入对应Tab列表页", step2],
                    "expected": ["原子项显示为编号+名称", exp2],
                    "priority": base_prio,
                    "test_type": base_type,
                }
            )

    llm_data["cases"] = new_cases
    return llm_data


def normalize_export_cases_once(llm_data: dict[str, Any]) -> dict[str, Any]:
    """导出场景收敛：仅保留报表内容对照，不包含下载流程。"""
    canonical_cases: list[dict[str, Any]] = []
    for tab, model_field in [("接待能力质检", "意向车型"), ("试驾能力质检", "试驾车型")]:
        canonical_cases.extend(
            [
                {
                    "module": "导出报表",
                    "submodule": tab,
                    "scene": "导出报表-基础字段对照",
                    "precondition": "车型XC70|到店|完成质检；已成功导出报表文件",
                    "biz_rule_point": "报表基础字段与列表页一致性验证",
                    "steps": ["打开导出报表", "对照列表页同一条客流记录的基础字段"],
                    "expected": [
                        f"客流编号、接待时间、客流类型、{model_field}在报表与列表页完全一致",
                        "字段值无错位、无缺失、无格式异常",
                    ],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "导出报表",
                    "submodule": tab,
                    "scene": "导出报表-原子项编号与名称对照",
                    "precondition": "车型XC70|到店|完成质检；已成功导出报表文件",
                    "biz_rule_point": "原子项编号+名称与列表页一致性验证",
                    "steps": ["打开导出报表原子项列", "对照列表页同环节原子项定义"],
                    "expected": ["原子项按“编号+名称”展示", "编号顺序和名称与列表页一致"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "导出报表",
                    "submodule": tab,
                    "scene": "导出报表-原子项结果值1对照",
                    "precondition": "存在至少1条原子项命中记录；已成功导出报表文件",
                    "biz_rule_point": "命中结果值1与列表页结果对照",
                    "steps": ["在列表页定位结果为命中的原子项", "在导出报表中定位同一原子项"],
                    "expected": ["导出报表该原子项值为1", "与列表页命中结果对照一致"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "导出报表",
                    "submodule": tab,
                    "scene": "导出报表-原子项结果值0对照",
                    "precondition": "存在至少1条原子项未命中记录；已成功导出报表文件",
                    "biz_rule_point": "未命中结果值0与列表页结果对照",
                    "steps": ["在列表页定位结果为未命中的原子项", "在导出报表中定位同一原子项"],
                    "expected": ["导出报表该原子项值为0", "与列表页未命中结果对照一致"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "导出报表",
                    "submodule": tab,
                    "scene": "导出报表-原子项结果值-对照",
                    "precondition": "存在至少1条不参与考核原子项记录；已成功导出报表文件",
                    "biz_rule_point": "不参与考核结果值-与列表页结果对照",
                    "steps": ["在列表页定位结果为不参与考核的原子项", "在导出报表中定位同一原子项"],
                    "expected": ["导出报表该原子项值为-", "与列表页不参与考核结果对照一致"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "导出报表",
                    "submodule": tab,
                    "scene": "导出报表-原子项结果值-（业务规则不考核）",
                    "precondition": "存在至少1条因业务规则不考核的原子项记录；已成功导出报表文件",
                    "biz_rule_point": "业务规则导致不考核时结果值-与列表页对照",
                    "steps": ["在列表页定位因业务规则不考核的原子项", "在导出报表中定位同一原子项"],
                    "expected": ["导出报表该原子项值为-", "与列表页同条记录保持一致"],
                    "priority": "P1",
                    "test_type": "功能",
                },
            ]
        )
    llm_data["cases"] = canonical_cases
    return llm_data


def normalize_detail_cases_once(llm_data: dict[str, Any]) -> dict[str, Any]:
    """详情页用例收敛：按功能点原子化并区分接待/试驾。"""
    canonical_cases: list[dict[str, Any]] = []
    for tab in ["接待能力质检", "试驾能力质检"]:
        canonical_cases.extend(
            [
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "基础信息-区块展示",
                    "precondition": "从列表页进入详情页",
                    "biz_rule_point": "基础信息完整展示验证",
                    "steps": ["进入详情页", "查看基础信息区块字段"],
                    "expected": ["基础信息区块可见", "字段值完整且与列表页对应记录一致"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "录音音频-播放验证",
                    "precondition": "详情页存在录音文件",
                    "biz_rule_point": "音频播放功能验证",
                    "steps": ["点击播放按钮", "观察播放进度条变化"],
                    "expected": ["音频开始播放", "进度条随时间推进"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "录音音频-暂停验证",
                    "precondition": "音频正在播放",
                    "biz_rule_point": "音频暂停功能验证",
                    "steps": ["点击暂停按钮", "观察播放状态"],
                    "expected": ["音频停止播放", "当前位置保持不变"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "录音音频-快进验证",
                    "precondition": "音频已加载",
                    "biz_rule_point": "音频快进功能验证",
                    "steps": ["点击快进按钮", "观察播放时间变化"],
                    "expected": ["播放时间向后跳转", "音频可继续正常播放"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "录音音频-倒退验证",
                    "precondition": "音频已加载且当前位置大于0",
                    "biz_rule_point": "音频倒退功能验证",
                    "steps": ["点击倒退按钮", "观察播放时间变化"],
                    "expected": ["播放时间向前回退", "音频可继续正常播放"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "录音音频-倍速验证",
                    "precondition": "音频已加载",
                    "biz_rule_point": "音频倍速切换功能验证",
                    "steps": ["切换倍速到2x", "观察播放语速与时长变化"],
                    "expected": ["倍速切换成功", "音频按设定倍速播放"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "录音音频-语音识别文本展示",
                    "precondition": "详情页存在语音识别结果",
                    "biz_rule_point": "语音识别文本可见性验证",
                    "steps": ["进入音频识别区块", "查看识别文本列表"],
                    "expected": ["识别文本可见", "文本与时间轴对应关系正确"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "录音音频-语音识别文本模糊搜索",
                    "precondition": "识别文本存在可搜索关键词",
                    "biz_rule_point": "识别文本模糊搜索验证",
                    "steps": ["输入关键词片段", "执行搜索"],
                    "expected": ["返回包含关键词的文本记录", "无匹配时显示空结果提示"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "质检结果-P1到P7分组展示",
                    "precondition": "详情页加载完成",
                    "biz_rule_point": "质检结果分组结构验证",
                    "steps": ["进入质检结果区块", "查看P1-P7分组标签"],
                    "expected": ["P1-P7分组均可见", "分组顺序与规则定义一致"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "质检结果-未命中大类置灰",
                    "precondition": "存在至少1个未命中大类",
                    "biz_rule_point": "未命中大类置灰显示验证",
                    "steps": ["定位未命中的P类标签", "观察该标签样式"],
                    "expected": ["未命中大类标签置灰", "点击置灰标签不出现命中明细"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "质检结果-命中显示✅规则验证",
                    "precondition": "列表页与详情页可对照同一条记录",
                    "biz_rule_point": "命中状态规则：命中显示✅",
                    "steps": ["进入质检结果区块", "定位命中原子项"],
                    "expected": ["命中原子项右侧显示✅", "命中项不显示❌或-"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "质检结果-未命中显示❌规则验证",
                    "precondition": "存在未命中原子项",
                    "biz_rule_point": "命中状态规则：未命中显示❌",
                    "steps": ["进入质检结果区块", "定位未命中原子项"],
                    "expected": ["未命中原子项右侧显示❌", "未命中项不显示✅或-"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "质检结果-不参与显示-规则验证",
                    "precondition": "存在不参与考核原子项",
                    "biz_rule_point": "命中状态规则：不参与显示-",
                    "steps": ["进入质检结果区块", "定位不参与考核原子项"],
                    "expected": ["不参与考核原子项右侧显示-", "不参与项不显示✅或❌"],
                    "priority": "P1",
                    "test_type": "功能",
                },
                {
                    "module": "详情页",
                    "submodule": tab,
                    "scene": "二级诊断group点击弹框",
                    "precondition": "存在group类型二级诊断项",
                    "biz_rule_point": "group类型弹框展开验证",
                    "steps": ["点击group类型二级诊断项", "观察是否弹出子类详情弹框"],
                    "expected": ["弹框正常打开", "弹框中展示对应子类诊断内容"],
                    "priority": "P1",
                    "test_type": "功能",
                },
            ]
        )
    llm_data["cases"] = canonical_cases
    return llm_data


def normalize_email_report_cases_once(llm_data: dict[str, Any]) -> dict[str, Any]:
    """邮件报表场景收敛：T-1 与 MTD 双报表、字段原子化、特殊计算独立。"""
    reports = [("员工报表-T-1日报", "T-1日报"), ("员工报表-MTD月报", "MTD月报")]
    # title 下字段（按截图）
    fields = [
        "统计日期",
        "大区",
        "小区",
        "经销商名称",
        "经销商代码",
        "员工名称",
        "员工账号",
        "AI能力质检得分",
        "实际得分",
        "P1-展厅接待",
        "P2-需求分析",
        "P3-品牌洗礼",
        "P4-产品介绍",
        "P5-试乘试驾",
        "P5-商谈成交",
        "P7-车辆交付",
    ]
    special_avg_rules = [
        "接待能力-不考核P5不计入平均",
        "接待能力-再次到店不参与P1不计入平均",
        "接待能力-仅交车不考核P2P3P4不计入平均",
        "接待能力-仅试驾不考核P2P3P4不计入平均",
        "接待能力-仅商谈价格不考核P2P3P4不计入平均",
        "接待能力-内容涉及商谈成交考核P6",
        "接待能力-内容涉及交车不考核P7不计入平均",
        "试驾能力-仅考核P5，其余不计入平均",
    ]
    calc_rules = [
        "单客流多标签组得分共享且唯一（4.3.2.1-4.3.2.4）",
        "单客流多模块组得分（5.6.1.2-5.6.1.3，group=2）",
        "单客流模块统计分值上限（4.3.1-4.3.9，MAX=15）",
    ]

    cases: list[dict[str, Any]] = []
    for submodule, report_name in reports:
        for field in fields:
            cases.append(
                {
                    "module": "邮件报表",
                    "submodule": submodule,
                    "scene": f"{report_name}-字段-{field}验证",
                    "precondition": f"{report_name}已生成",
                    "biz_rule_point": f"{field}字段展示与取值规则验证",
                    "steps": ["打开邮件报表文件", f"核对“{field}”列的数据与口径"],
                    "expected": [f"{field}列存在且列名正确", f"{field}列取值符合定义，无错位无缺失"],
                    "priority": "P1",
                    "test_type": "功能",
                }
            )
        for rule in special_avg_rules:
            cases.append(
                {
                    "module": "邮件报表",
                    "submodule": submodule,
                    "scene": f"{report_name}-特殊平均规则-{rule}",
                    "precondition": "存在满足该特殊规则的数据样本",
                    "biz_rule_point": rule,
                    "steps": ["在报表中定位样本数据", "核对对应项是否参与平均值计算"],
                    "expected": ["不计入平均的项未进入分母/分子统计", "平均值结果符合规则口径"],
                    "priority": "P1",
                    "test_type": "功能",
                }
            )
        for rule in calc_rules:
            cases.append(
                {
                    "module": "邮件报表",
                    "submodule": submodule,
                    "scene": f"{report_name}-特殊计算-{rule}",
                    "precondition": "存在满足该计算场景的客流样本",
                    "biz_rule_point": rule,
                    "steps": ["定位对应样本明细", "核对报表中的分值计算结果"],
                    "expected": ["计算结果符合该特殊计算规则", "同一客流在跨标签/跨模块统计中无重复计分"],
                    "priority": "P1",
                    "test_type": "功能",
                }
            )
    llm_data["cases"] = cases
    return llm_data


def normalize_l2l3_export_cases_once(llm_data: dict[str, Any]) -> dict[str, Any]:
    cases = llm_data.get("cases")
    if not isinstance(cases, list):
        return llm_data

    normalized: list[dict[str, Any]] = []
    for case in cases:
        if not isinstance(case, dict):
            continue
        scene = str(case.get("scene", ""))
        rule = str(case.get("biz_rule_point", ""))
        pre = str(case.get("precondition", ""))
        steps = case.get("steps", [])
        expected = case.get("expected", [])
        steps_text = " ".join([str(x) for x in steps]) if isinstance(steps, list) else str(steps)
        expected_text = (
            " ".join([str(x) for x in expected]) if isinstance(expected, list) else str(expected)
        )
        combined = f"{scene}{rule}{pre}{steps_text}{expected_text}"

        case["module"] = "DTS" if "DTS" in combined else "4S/卫星店"
        case["submodule"] = "分车型报表导出"
        case["precondition"] = _normalize_l2l3_quarter_precondition(pre)
        normalized.append(case)

    def is_title_case(case: dict[str, Any]) -> bool:
        text = normalize_label(str(case.get("scene", "")) + str(case.get("biz_rule_point", "")))
        return "title" in text or "sheet名称为" in str(case.get("scene", ""))

    def is_unselected_sheet_case(case: dict[str, Any]) -> bool:
        text = normalize_label(str(case.get("scene", "")) + str(case.get("biz_rule_point", "")))
        return "4个sheet" in text or "4个固定模型sheet" in text or "4种车型sheet" in text

    retained: list[dict[str, Any]] = []
    for case in normalized:
        if case.get("module") == "4S/卫星店" and (is_title_case(case) or is_unselected_sheet_case(case)):
            continue
        if case.get("module") == "DTS" and is_unselected_sheet_case(case):
            continue
        retained.append(case)

    def make_title_case(store_type: str, sheet_name: str, title_text: str) -> dict[str, Any]:
        return {
            "module": "DTS" if "DTS" in store_type else "4S/卫星店",
            "submodule": "分车型报表导出",
            "scene": f"{store_type}导出报表中sheet名称为{sheet_name}时title展示验证",
            "precondition": f"用户已登录，选择门店类型为{store_type}，时间范围为同一季度内有效日期，未选择具体车型",
            "biz_rule_point": f"验证{store_type}导出Excel中{sheet_name} sheet的title展示正确",
            "steps": [
                "进入分车型报表导出页面",
                f"选择门店类型为{store_type}",
                "选择同一季度内有效日期范围",
                "不选择具体车型",
                "点击导出并打开下载文件",
                f"查看名为“{sheet_name}”的sheet",
            ],
            "expected": [f"该sheet第一行title显示为：{title_text}"],
            "priority": "P1",
            "test_type": "功能",
        }

    def make_unselected_sheet_case(store_type: str) -> dict[str, Any]:
        return {
            "module": "DTS" if "DTS" in store_type else "4S/卫星店",
            "submodule": "分车型报表导出",
            "scene": f"{store_type}未选择车型时导出4种固定车型sheet验证",
            "precondition": f"用户已登录，选择门店类型为{store_type}，时间范围为同一季度内有效日期，未选择具体车型",
            "biz_rule_point": f"验证{store_type}在未选择车型时导出Excel包含油车&T8、XC70、EX30、EM90四种车型sheet",
            "steps": [
                "进入分车型报表导出页面",
                f"选择门店类型为{store_type}",
                "选择同一季度内有效日期范围",
                "不选择具体车型",
                "点击导出并打开下载文件",
            ],
            "expected": ["导出Excel包含4个sheet，名称依次为：油车&T8、XC70、EX30、EM90"],
            "priority": "P1",
            "test_type": "功能",
        }

    backfill_cases = [
        make_title_case("4S", "油车&T8", "油车&T8 Q1"),
        make_title_case("4S", "XC70", "XC70 Q1"),
        make_title_case("4S", "EX30", "EX30 Q1"),
        make_title_case("4S", "EM90", "EM90 Q1"),
        make_title_case("4S（含卫星店）", "油车&T8", "油车&T8 Q1"),
        make_title_case("4S（含卫星店）", "XC70", "XC70 Q1"),
        make_title_case("4S（含卫星店）", "EX30", "EX30 Q1"),
        make_title_case("4S（含卫星店）", "EM90", "EM90 Q1"),
        make_title_case("卫星店", "油车&T8", "油车&T8 Q1"),
        make_title_case("卫星店", "XC70", "XC70 Q1"),
        make_title_case("卫星店", "EX30", "EX30 Q1"),
        make_title_case("卫星店", "EM90", "EM90"),
        make_unselected_sheet_case("4S"),
        make_unselected_sheet_case("4S（含卫星店）"),
        make_unselected_sheet_case("卫星店"),
        make_unselected_sheet_case("DTS"),
    ]

    def has_same_case(target: dict[str, Any]) -> bool:
        target_key = normalize_label(
            str(target.get("module", ""))
            + str(target.get("submodule", ""))
            + str(target.get("scene", ""))
            + str(target.get("biz_rule_point", ""))
        )
        for case in retained:
            if not isinstance(case, dict):
                continue
            key = normalize_label(
                str(case.get("module", ""))
                + str(case.get("submodule", ""))
                + str(case.get("scene", ""))
                + str(case.get("biz_rule_point", ""))
            )
            if key == target_key:
                return True
        return False

    for case in backfill_cases:
        if not has_same_case(case):
            retained.append(case)

    llm_data["cases"] = retained
    return llm_data


def normalize_l2l3_agg_export_cases_once(llm_data: dict[str, Any]) -> dict[str, Any]:
    """车型聚合导出：统一 module/submodule 与季度表述；不做分车型 sheet 回填。"""
    cases = llm_data.get("cases")
    if not isinstance(cases, list):
        return llm_data

    normalized: list[dict[str, Any]] = []
    for case in cases:
        if not isinstance(case, dict):
            continue
        scene = str(case.get("scene", ""))
        rule = str(case.get("biz_rule_point", ""))
        pre = str(case.get("precondition", ""))
        steps = case.get("steps", [])
        expected = case.get("expected", [])
        steps_text = " ".join([str(x) for x in steps]) if isinstance(steps, list) else str(steps)
        expected_text = (
            " ".join([str(x) for x in expected]) if isinstance(expected, list) else str(expected)
        )
        combined = f"{scene}{rule}{pre}{steps_text}{expected_text}"

        case["module"] = "DTS" if "DTS" in combined else "4S/卫星店"
        case["submodule"] = "车型聚合报表导出"
        case["precondition"] = _normalize_l2l3_quarter_precondition(pre)
        normalized.append(case)

    llm_data["cases"] = normalized
    return llm_data


def normalize_new_energy_ai_badge_cases_once(llm_data: dict[str, Any]) -> dict[str, Any]:
    """新能源 AI 铭牌：module 为 PC端/企微端；submodule 为看板总览等业务名，不含 PC-/企微- 前缀。"""
    cases = llm_data.get("cases")
    if not isinstance(cases, list):
        return llm_data
    for case in cases:
        if not isinstance(case, dict):
            continue
        sub = str(case.get("submodule", "")).strip()
        if sub.startswith("PC-"):
            case["module"] = "PC端"
            case["submodule"] = sub[3:].strip() or sub
        elif sub.startswith("企微-"):
            case["module"] = "企微端"
            case["submodule"] = sub[4:].strip() or sub
        mod = str(case.get("module", "")).strip()
        if mod in ("PC", "PC ", "pc", "pc端"):
            case["module"] = "PC端"
        elif mod in ("企微", "企业微信", "企微 ", "wecom"):
            case["module"] = "企微端"
    return llm_data


def normalize_label(label: str) -> str:
    clean = re.sub(r"\s+", "", str(label))
    clean = clean.replace("：", "").replace(":", "")
    return clean


def extract_json_from_text(text: str) -> dict[str, Any]:
    raw = text.strip()
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        pass

    match = re.search(r"\{[\s\S]*\}", raw)
    if not match:
        raise SystemExit("模型返回内容不是有效 JSON，请检查模型/提示词配置。")
    try:
        return json.loads(match.group(0))
    except json.JSONDecodeError as exc:
        raise SystemExit(f"模型返回 JSON 解析失败: {exc}") from exc


def call_llm(
    *,
    base_url: str,
    api_key: str,
    model: str,
    prompt: str,
    image_paths: list[Path] | None = None,
    timeout_sec: int = 120,
    retry_on_timeout: int = 1,
) -> dict[str, Any]:
    endpoint = base_url.rstrip("/") + "/chat/completions"

    def to_data_url(path: Path) -> str:
        mime_type, _ = mimetypes.guess_type(str(path))
        mime = mime_type or "image/png"
        data = base64.b64encode(path.read_bytes()).decode("ascii")
        return f"data:{mime};base64,{data}"

    user_content: str | list[dict[str, Any]]
    if image_paths:
        blocks: list[dict[str, Any]] = [{"type": "text", "text": prompt}]
        for idx, image_path in enumerate(image_paths, start=1):
            if not image_path.exists():
                continue
            tab_desc = "接待能力质检列表截图" if idx == 1 else "试驾能力质检列表截图"
            blocks.append({"type": "text", "text": f"图片{idx}：{tab_desc}"})
            blocks.append(
                {
                    "type": "image_url",
                    "image_url": {"url": to_data_url(image_path)},
                }
            )
        user_content = blocks
    else:
        user_content = prompt

    payload = {
        "model": model,
        "temperature": 0.1,
        "messages": [
            {"role": "system", "content": "你是软件测试用例设计专家。"},
            {"role": "user", "content": user_content},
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
                print(f"模型请求超时，第 {attempt}/{attempts} 次失败，等待 3 秒后自动重试...")
                time.sleep(3)
                continue
            raise SystemExit(f"模型调用失败 HTTP {exc.code}: {detail}") from exc
        except socket.timeout as exc:
            last_error = exc
            if attempt < attempts:
                print(f"模型请求超时，第 {attempt}/{attempts} 次失败，等待 3 秒后自动重试...")
                time.sleep(3)
                continue
            raise SystemExit(f"模型调用超时：{exc}") from exc
        except urllib.error.URLError as exc:
            last_error = exc
            reason_text = str(getattr(exc, "reason", exc))
            is_timeout = "timed out" in reason_text.lower() or "timeout" in reason_text.lower()
            if is_timeout and attempt < attempts:
                print(f"模型请求超时，第 {attempt}/{attempts} 次失败，等待 3 秒后自动重试...")
                time.sleep(3)
                continue
            raise SystemExit(f"模型调用失败: {exc}") from exc

    if not body:
        raise SystemExit(f"模型调用失败: {last_error}")

    data = json.loads(body)
    try:
        content = data["choices"][0]["message"]["content"]
    except Exception as exc:  # pragma: no cover
        raise SystemExit(f"模型响应结构异常: {body}") from exc
    return extract_json_from_text(content)


def rows_from_llm_json(
    llm_data: dict[str, Any],
    defaults: dict[str, Any],
    case_id_prefix: str = "LLM-RPT",
) -> list[dict[str, str]]:
    cases = llm_data.get("cases")
    if not isinstance(cases, list) or not cases:
        raise SystemExit("模型返回缺少 cases 列表或为空。")

    rows: list[dict[str, str]] = []

    def normalize_step_text(text: Any) -> str:
        raw = str(text).strip()
        raw = re.sub(r"^\s*[\-\*\u2022]\s*", "", raw)
        raw = re.sub(r"^\s*\d+(?:\.\d+)*[.)、]\s*", "", raw)
        return raw.strip()

    for case in cases:
        if not isinstance(case, dict):
            continue
        steps = case.get("steps", [])
        expected = case.get("expected", [])
        steps_list = steps if isinstance(steps, list) else [str(steps)]
        expected_list = expected if isinstance(expected, list) else [str(expected)]
        cleaned_steps = [normalize_step_text(s) for s in steps_list if normalize_step_text(s)]
        cleaned_expected = [normalize_step_text(e) for e in expected_list if normalize_step_text(e)]
        steps_cell = "；".join([f"{i}.{s}" for i, s in enumerate(cleaned_steps, start=1)])
        expected_cell = "；".join(
            [f"{i}.{e}" for i, e in enumerate(cleaned_expected, start=1)]
        )

        rows.append(
            {
                "case_id": "",
                "_scene": str(case.get("scene", "")),
                "system_name": str(defaults.get("系统名称", "智能工牌系统")),
                "module": str(case.get("module", "未分类模块")),
                "submodule": str(case.get("submodule", case.get("module", "默认子模块"))),
                "biz_point": str(defaults.get("业务点", "功能测试")),
                "role": str(defaults.get("角色", "所有用户")),
                "test_account": str(defaults.get("测试账号", "QA")),
                "region": str(defaults.get("覆盖大区", "全区")),
                "case_level": str(defaults.get("用例等级", "Medium: P3")),
                "precondition": str(case.get("precondition", "测试环境可用")),
                "biz_rule_point": str(case.get("biz_rule_point", case.get("scene", "需求规则验证"))),
                "steps": steps_cell or "1.按需求执行操作",
                "expected": expected_cell or "1.结果符合需求定义",
                "test_result": "",
                "remark": "",
            }
        )

    if not rows:
        raise SystemExit("模型返回的 cases 无有效数据。")

    def tab_order(submodule: str) -> int:
        text = normalize_label(submodule)
        if "员工报表-T-1日报" in submodule or "T-1日报" in text:
            return 0
        if "员工报表-MTD月报" in submodule or "MTD月报" in text:
            return 1
        if "接待能力质检" in text:
            return 2
        if "试驾能力质检" in text:
            return 3
        return 9

    def module_order(module: str) -> int:
        text = normalize_label(module)
        if "4S/卫星店" in module or "4S卫星店" in text:
            return 0
        if "DTS" in text:
            return 1
        return 9

    def point_order(scene: str, rule: str) -> int:
        text = normalize_label(scene + rule)
        if "筛选" in text:
            return 0
        if "字段" in text:
            return 0
        if "查询" in text:
            return 1
        if "导出" in text:
            return 2
        if "重置" in text:
            return 3
        return 9

    rows.sort(
        key=lambda r: (
            module_order(str(r.get("module", ""))),
            tab_order(str(r.get("submodule", ""))),
            point_order(str(r.get("_scene", "")), str(r.get("biz_rule_point", ""))),
            normalize_label(str(r.get("biz_rule_point", ""))),
        )
    )
    for idx, row in enumerate(rows, start=1):
        row["case_id"] = f"{case_id_prefix}-{idx:03d}"
        row.pop("_scene", None)
    return rows


def project_rows_by_mapping(
    internal_rows: list[dict[str, str]],
    fields_order: list[str],
    field_source: dict[str, str],
) -> list[list[str]]:
    result: list[list[str]] = []
    for row in internal_rows:
        out_row: list[str] = []
        for field_key in fields_order:
            source_key = str(field_source[field_key])
            out_row.append(sanitize_excel_text(str(row.get(source_key, ""))))
        result.append(out_row)
    return result


def save_excel(
    output_path: Path,
    sheet_name: str,
    columns: list[str],
    rows: list[list[str]],
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(columns)
    for row in rows:
        ws.append(row)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def save_json(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="调用大模型分析需求并生成测试用例(JSON+Excel)")
    parser.add_argument("--config", default="config/testcase_config.yaml", help="配置文件路径")
    parser.add_argument("--output-json", default="output/runtime/testcases_llm.json", help="JSON 输出路径")
    parser.add_argument("--output-excel", default="output/runtime/testcases_llm.xlsx", help="Excel 输出路径")
    parser.add_argument("--dry-run", action="store_true", help="不调用模型，只生成请求预览文件")
    parser.add_argument(
        "--llm-timeout",
        type=int,
        default=300,
        help="模型 HTTP 请求超时秒数（长提示词或 qwen 建议 300 以上）",
    )
    parser.add_argument(
        "--api-key-file",
        default="",
        help="API Key 文件路径（仅首行有效）；环境变量未设置时可从此读取，勿提交到仓库",
    )
    parser.add_argument(
        "--llm-timeout-retries",
        type=int,
        default=1,
        help="模型超时后的自动重试次数；仅对 timeout 类错误生效",
    )
    parser.add_argument(
        "--pdf-filters-only",
        action="store_true",
        help="仅使用 PDF 中筛选项/查询条件描述作为大模型输入",
    )
    parser.add_argument(
        "--image-paths",
        nargs="*",
        default=[],
        help="附加给大模型的界面图片路径（按业务场景顺序传入）",
    )
    parser.add_argument(
        "--input-paths",
        nargs="*",
        default=[],
        help="指定本次分析的需求文件路径列表；传入后不再扫描 config.input_dir",
    )
    parser.add_argument(
        "--usecase",
        choices=[
            "filters",
            "list_quality",
            "export_file_info",
            "detail_page",
            "email_report",
            "l2l3_page_function",
            "l2l3_export_report",
            "l2l3_agg",
            "l2l3_agg_page_function",
            "l2l3_agg_export_report",
            "new_energy_ai_badge",
        ],
        default="filters",
        help="生成场景：filters=筛选项，list_quality=列表页与原子项规则，export_file_info=导出文件信息，detail_page=详情页功能，email_report=员工邮件报表，l2l3_page_function=L2L3分车型页面功能，l2l3_export_report=L2L3分车型报表导出，l2l3_agg=L2L3车型聚合（统一提示词，侧重补充测试点），l2l3_agg_page_function=l2l3_agg 别名，l2l3_agg_export_report=l2l3_agg 别名，new_energy_ai_badge=新能源进AI铭牌（卫星店口径）",
    )
    args = parser.parse_args()

    root = Path(__file__).resolve().parent.parent
    config = read_yaml((root / args.config).resolve())
    mapping = read_yaml((root / config["field_mapping_file"]).resolve())
    rules_text = Path(root / config["rules_file"]).read_text(encoding="utf-8")

    input_dir = root / config["input_dir"]
    input_paths = [Path(p).expanduser().resolve() for p in args.input_paths if str(p).strip()]
    docs = (
        load_requirements_for_pdf_filters_from_paths(input_paths)
        if args.pdf_filters_only and input_paths
        else load_requirements_for_pdf_filters(input_dir)
        if args.pdf_filters_only
        else load_requirements_from_paths(input_paths)
        if input_paths
        else load_requirements(input_dir)
    )
    prompt = (
        build_prompt_list_quality(docs, rules_text)
        if args.usecase == "list_quality"
        else build_prompt_export_file_info(docs, rules_text)
        if args.usecase == "export_file_info"
        else build_prompt_detail_page(docs, rules_text)
        if args.usecase == "detail_page"
        else build_prompt_email_report(docs, rules_text)
        if args.usecase == "email_report"
        else build_prompt_l2l3_page_function(docs, rules_text)
        if args.usecase == "l2l3_page_function"
        else build_prompt_l2l3_export_report(docs, rules_text)
        if args.usecase == "l2l3_export_report"
        else build_prompt_l2l3_agg(docs, rules_text)
        if args.usecase == "l2l3_agg"
        else build_prompt_l2l3_agg_page_function(docs, rules_text)
        if args.usecase == "l2l3_agg_page_function"
        else build_prompt_l2l3_agg_export_report(docs, rules_text)
        if args.usecase == "l2l3_agg_export_report"
        else build_prompt_new_energy_ai_badge(docs, rules_text)
        if args.usecase == "new_energy_ai_badge"
        else build_prompt(docs, rules_text)
    )

    llm_cfg = config.get("llm", {}) if isinstance(config.get("llm", {}), dict) else {}
    base_url = str(llm_cfg.get("base_url", "https://api.openai.com/v1"))
    model = str(llm_cfg.get("model", "gpt-4.1-mini"))
    env_key_name = str(llm_cfg.get("api_key_env", "LLM_API_KEY"))
    api_key = resolve_api_key(
        env_key_name=env_key_name,
        root=root,
        llm_cfg=llm_cfg,
        cli_api_key_file=str(args.api_key_file),
    )

    preview_path = root / "output/runtime/llm_request_preview.json"
    save_json(
        preview_path,
        {
            "base_url": base_url,
            "model": model,
            "api_key_env": env_key_name,
            "pdf_filters_only": args.pdf_filters_only,
            "usecase": args.usecase,
            "prompt_preview": prompt[:4000],
            "requirements_count": len(docs),
        },
    )

    if args.dry_run or not api_key:
        template = {
            "cases": [
                {
                    "module": "示例模块",
                    "submodule": "示例子模块",
                    "scene": "示例场景",
                    "precondition": "环境准备完成",
                    "biz_rule_point": "满足规则",
                    "steps": ["执行步骤1", "执行步骤2"],
                    "expected": ["预期结果1", "预期结果2"],
                    "priority": "P2",
                    "test_type": "功能",
                }
            ],
            "note": "未检测到可用 API Key，当前为模板输出。配置环境变量后可获得真实模型结果。",
        }
        save_json(root / args.output_json, template)
        print(f"已生成请求预览: {preview_path}")
        print(f"已生成模板 JSON: {root / args.output_json}")
        print(f"未检测到环境变量 {env_key_name}，跳过模型调用。")
        return

    image_paths = [Path(p).expanduser().resolve() for p in args.image_paths if str(p).strip()]
    llm_data = call_llm(
        base_url=base_url,
        api_key=api_key,
        model=model,
        prompt=prompt,
        image_paths=image_paths,
        timeout_sec=max(30, int(args.llm_timeout)),
        retry_on_timeout=max(0, int(args.llm_timeout_retries)),
    )
    if args.usecase == "list_quality":
        llm_data = normalize_list_quality_cases_once(llm_data)
        llm_data = split_compound_tag_assertions_once(llm_data)
    if args.usecase == "export_file_info":
        llm_data = normalize_export_cases_once(llm_data)
    if args.usecase == "detail_page":
        llm_data = normalize_detail_cases_once(llm_data)
    if args.usecase == "email_report":
        llm_data = normalize_email_report_cases_once(llm_data)
    if args.usecase == "l2l3_export_report":
        llm_data = normalize_l2l3_export_cases_once(llm_data)
    if args.usecase in ("l2l3_agg", "l2l3_agg_page_function", "l2l3_agg_export_report"):
        llm_data = normalize_l2l3_agg_export_cases_once(llm_data)
    if args.usecase == "new_energy_ai_badge":
        llm_data = normalize_new_energy_ai_badge_cases_once(llm_data)
    save_json(root / args.output_json, llm_data)

    fields_order = [str(x) for x in mapping["fields_order"]]
    field_headers = {str(k): str(v) for k, v in mapping["field_headers"].items()}
    field_source = {str(k): str(v) for k, v in mapping["field_source"].items()}
    columns = [field_headers[key] for key in fields_order]

    rows = rows_from_llm_json(llm_data, config.get("defaults", {}))
    excel_rows = project_rows_by_mapping(rows, fields_order, field_source)
    save_excel(
        output_path=root / args.output_excel,
        sheet_name=str(config.get("sheet_name", "测试用例")),
        columns=columns,
        rows=excel_rows,
    )

    print(f"已生成 JSON: {root / args.output_json}")
    print(f"已生成 Excel: {root / args.output_excel}")
    print(f"用例数量: {len(excel_rows)}")


if __name__ == "__main__":
    main()
