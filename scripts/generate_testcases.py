#!/usr/bin/env python3
"""根据 Markdown需求文档生成 Excel 测试用例。"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import Workbook

try:
    import yaml  # type: ignore
except Exception as exc:  # pragma: no cover
    raise SystemExit(
        "缺少依赖 PyYAML，请先安装: python3 -m pip install pyyaml openpyxl"
    ) from exc


@dataclass
class RequirementDoc:
    """需求文档解析后的结构化对象。"""

    title: str
    module: str
    submodule: str
    scenes: list[str]
    preconditions: list[str]
    business_rules: list[str]
    steps: list[str]
    expectations: list[str]
    image_notes: list[str]


def read_yaml(path: Path) -> dict[str, Any]:
    """读取 YAML 文件并返回字典。"""
    if not path.exists():
        raise SystemExit(f"文件不存在: {path}")

    with path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def read_config(config_path: Path) -> dict[str, Any]:
    """读取主配置并做必要字段校验。"""
    data = read_yaml(config_path)

    required_keys = [
        "title",
        "sheet_name",
        "input_dir",
        "rules_file",
        "field_mapping_file",
        "output_file",
    ]
    missing = [k for k in required_keys if k not in data]
    if missing:
        raise SystemExit(f"配置缺少字段: {', '.join(missing)}")

    data.setdefault("defaults", {})
    return data


def read_field_mapping(mapping_path: Path) -> dict[str, Any]:
    """读取字段映射配置。"""
    data = read_yaml(mapping_path)

    required_keys = ["fields_order", "field_headers", "field_source"]
    missing = [k for k in required_keys if k not in data]
    if missing:
        raise SystemExit(f"字段映射配置缺少字段: {', '.join(missing)}")

    fields_order = data.get("fields_order")
    field_headers = data.get("field_headers")
    field_source = data.get("field_source")

    if not isinstance(fields_order, list) or not fields_order:
        raise SystemExit("fields_order 必须是非空列表")
    if not isinstance(field_headers, dict) or not isinstance(field_source, dict):
        raise SystemExit("field_headers/field_source 必须为对象映射")

    for key in fields_order:
        if key not in field_headers:
            raise SystemExit(f"field_headers 缺少字段: {key}")
        if key not in field_source:
            raise SystemExit(f"field_source 缺少字段: {key}")

    return data


def read_rules(rule_path: Path) -> list[str]:
    """读取规则文件并抽取纯文本规则项。"""
    if not rule_path.exists():
        raise SystemExit(f"规则文件不存在: {rule_path}")

    lines = rule_path.read_text(encoding="utf-8").splitlines()
    normalized: list[str] = []

    for line in lines:
        line = line.strip()
        if not line:
            continue

        line = re.sub(r"^\d+[.)]\s*", "", line)
        line = re.sub(r"^[-*]\s*", "", line)

        if line and not line.startswith("#") and not line.startswith("<!--"):
            normalized.append(line)

    return normalized


def extract_title(text: str) -> str:
    """提取一级标题。"""
    m = re.search(r"^#\s+(.+)$", text, flags=re.MULTILINE)
    return m.group(1).strip() if m else ""


def normalize_module_from_name(name: str) -> str:
    """按文件名推断模块名：REQ_登录_xxx -> 登录。"""
    if "_" in name:
        parts = [p for p in name.split("_") if p]
        if len(parts) >= 2:
            return parts[1]
    return name


def extract_section_list(text: str, heading: str) -> list[str]:
    """提取某个二级标题下的列表项。"""
    pattern = rf"^##\s*{re.escape(heading)}\s*$([\s\S]*?)(?=^##\s*|\Z)"
    m = re.search(pattern, text, flags=re.MULTILINE)
    if not m:
        return []

    block = m.group(1)
    items: list[str] = []
    for line in block.splitlines():
        line = line.strip()
        if not line:
            continue
        if line.startswith("<!--") and line.endswith("-->"):
            continue

        line = re.sub(r"^[-*]\s+", "", line)
        line = re.sub(r"^\d+[.)]\s+", "", line)
        if line:
            items.append(line)

    return items


def _extract_markdown_image_paths(text: str) -> list[tuple[str, str]]:
    """提取 Markdown/HTML 中的图片引用 (alt, src)。"""
    image_refs: list[tuple[str, str]] = []

    md_image_pattern = r"!\[([^\]]*)\]\(([^)]+)\)"
    for alt, src in re.findall(md_image_pattern, text):
        clean_src = src.strip().split()[0].strip("<>")
        image_refs.append((alt.strip(), clean_src))

    html_image_pattern = r'<img[^>]*src=["\']([^"\']+)["\'][^>]*>'
    for src in re.findall(html_image_pattern, text, flags=re.IGNORECASE):
        image_refs.append(("html_img", src.strip()))

    return image_refs


def _extract_text_from_image(image_path: Path) -> str:
    """尝试从图片 OCR 提取文本；依赖缺失或失败时返回空字符串。"""
    try:
        from PIL import Image  # type: ignore
        import pytesseract  # type: ignore
    except Exception:
        return ""

    try:
        text = pytesseract.image_to_string(Image.open(image_path), lang="chi_sim+eng")
    except Exception:
        return ""

    normalized = " ".join(text.split())
    return normalized[:120]


def extract_image_notes(text: str, md_path: Path) -> list[str]:
    """抽取需求中的图片信息，并尽可能附带 OCR 文本。"""
    notes: list[str] = []
    seen: set[str] = set()

    for alt, raw_src in _extract_markdown_image_paths(text):
        src = raw_src.split("#")[0].split("?")[0].strip()
        if not src:
            continue
        if src.startswith(("http://", "https://", "data:")):
            note = f"引用远程图片：{src}"
            if note not in seen:
                notes.append(note)
                seen.add(note)
            continue

        img_path = (md_path.parent / src).resolve()
        if not img_path.exists():
            note = f"图片未找到：{src}"
            if note not in seen:
                notes.append(note)
                seen.add(note)
            continue

        ocr_text = _extract_text_from_image(img_path)
        alt_text = alt or "未填写说明"
        base_note = f"图片：{img_path.name}（说明：{alt_text}）"
        note = f"{base_note}，识别文本：{ocr_text}" if ocr_text else base_note
        if note not in seen:
            notes.append(note)
            seen.add(note)

    return notes


def read_markdown(path: Path) -> RequirementDoc:
    """读取单个需求 Markdown，抽取用于生成测试用例的数据。"""
    text = path.read_text(encoding="utf-8")

    title = extract_title(text) or path.stem
    module = normalize_module_from_name(path.stem)
    submodule = module

    normal_flow = extract_section_list(text, "正常流程")
    exception_flow = extract_section_list(text, "异常流程")
    business_rules = extract_section_list(text, "业务规则")
    boundaries = extract_section_list(text, "边界条件")
    image_notes = extract_image_notes(text, path)

    preconditions: list[str] = []
    if business_rules:
        preconditions.extend([f"满足业务规则：{x}" for x in business_rules])
    if boundaries:
        preconditions.extend([f"满足边界要求：{x}" for x in boundaries])
    if not preconditions:
        preconditions = ["管理员登录"]

    scenes: list[str] = []
    if normal_flow:
        scenes.append("正常流程验证")
    if exception_flow:
        scenes.append("异常流程验证")
    if boundaries:
        scenes.append("边界条件验证")
    if not scenes:
        scenes.append("基础功能验证")

    steps = normal_flow[:] if normal_flow else ["按需求执行主流程"]

    expectations = ["页面/接口返回符合需求定义"]
    if exception_flow:
        expectations.append("异常场景有正确拦截与提示")
    if image_notes:
        expectations.append("图片展示与描述一致，关键文案可识别")

    return RequirementDoc(
        title=title,
        module=module,
        submodule=submodule,
        scenes=scenes,
        preconditions=preconditions,
        business_rules=business_rules,
        steps=steps,
        expectations=expectations,
        image_notes=image_notes,
    )


def _read_pdf_text(path: Path) -> str:
    """读取 PDF 文本；缺少依赖时给出明确提示。"""
    try:
        from pypdf import PdfReader  # type: ignore
    except Exception as exc:
        raise SystemExit(
            "检测到 PDF 需求文件，但缺少依赖 pypdf，请先安装: python3 -m pip install pypdf"
        ) from exc

    reader = PdfReader(str(path))
    pages = [page.extract_text() or "" for page in reader.pages]
    return "\n".join(pages)


def read_pdf(path: Path) -> RequirementDoc:
    """读取单个 PDF 需求文档并抽取用于生成测试用例的数据。"""
    text = _read_pdf_text(path)
    if not text.strip():
        text = path.stem

    title = extract_title(text) or path.stem
    module = normalize_module_from_name(path.stem)
    submodule = module

    normal_flow = extract_section_list(text, "正常流程")
    exception_flow = extract_section_list(text, "异常流程")
    business_rules = extract_section_list(text, "业务规则")
    boundaries = extract_section_list(text, "边界条件")

    if not normal_flow:
        candidate_lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        normal_flow = [
            re.sub(r"^\d+[.)、]\s*", "", ln)
            for ln in candidate_lines
            if re.match(r"^\d+[.)、]\s*", ln)
        ][:5]
        if not normal_flow:
            normal_flow = ["按需求文档执行主流程"]

    preconditions: list[str] = []
    if business_rules:
        preconditions.extend([f"满足业务规则：{x}" for x in business_rules])
    if boundaries:
        preconditions.extend([f"满足边界要求：{x}" for x in boundaries])
    if not preconditions:
        preconditions = ["测试环境可用，具备执行权限"]

    scenes: list[str] = []
    if normal_flow:
        scenes.append("正常流程验证")
    if exception_flow:
        scenes.append("异常流程验证")
    if boundaries:
        scenes.append("边界条件验证")
    if not scenes:
        scenes.append("基础功能验证")

    expectations = ["结果符合需求文档定义"]
    if exception_flow:
        expectations.append("异常场景有正确拦截与提示")
    if boundaries:
        expectations.append("边界值处理符合需求")

    return RequirementDoc(
        title=title,
        module=module,
        submodule=submodule,
        scenes=scenes,
        preconditions=preconditions,
        business_rules=business_rules,
        steps=normal_flow,
        expectations=expectations,
        image_notes=[],
    )


def read_requirement(path: Path) -> RequirementDoc:
    """根据文件扩展名读取需求文档。"""
    suffix = path.suffix.lower()
    if suffix == ".md":
        return read_markdown(path)
    if suffix == ".pdf":
        return read_pdf(path)
    raise SystemExit(f"不支持的需求文件类型: {path}")


def extract_abnormal_steps(doc: RequirementDoc) -> list[str]:
    """异常场景步骤提取。"""
    abnormal = [s for s in doc.steps if "错误" in s or "异常" in s or "锁定" in s]
    if abnormal:
        return abnormal
    return ["构造错误输入或不满足前置条件", "执行提交操作"]


def extract_boundary_steps(doc: RequirementDoc) -> list[str]:
    """边界场景步骤提取。"""
    boundary_candidates = [
        p for p in doc.preconditions if "边界" in p or "最" in p or "长度" in p
    ]
    if boundary_candidates:
        return ["选择临界值数据", "执行关键操作", "校验处理结果"]
    return ["构造临界输入", "执行流程", "检查系统处理"]


def format_numbered_cell(lines: list[str]) -> str:
    """把多条文本合并到同一单元格，格式：1.xxx；2.xxx。"""
    cleaned = [x.strip() for x in lines if x.strip()]
    return "；".join([f"{i}.{text}" for i, text in enumerate(cleaned, start=1)])


def sanitize_excel_text(value: str) -> str:
    """清理 Excel 单元格不支持的控制字符。"""
    return re.sub(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]", "", value)


def build_internal_rows(
    doc: RequirementDoc,
    case_start_index: int,
    defaults: dict[str, Any],
    rule_lines: list[str],
) -> list[dict[str, str]]:
    """生成内部标准字段行数据。"""
    rows: list[dict[str, str]] = []

    system_name = str(defaults.get("系统名称", "智能工牌系统"))
    biz_point = str(defaults.get("业务点", "功能测试"))
    role = str(defaults.get("角色", "所有用户"))
    test_account = str(defaults.get("测试账号", "QA"))
    region = str(defaults.get("覆盖大区", "全区"))
    case_level = str(defaults.get("用例等级", "Medium: P3"))

    fallback_biz_rule = "；".join(rule_lines[:2]) if rule_lines else ""
    biz_rule_point = "；".join(doc.business_rules) if doc.business_rules else fallback_biz_rule
    if doc.image_notes:
        image_rule = "；".join(doc.image_notes)
        biz_rule_point = f"{biz_rule_point}；{image_rule}" if biz_rule_point else image_rule

    for idx, scene in enumerate(doc.scenes, start=case_start_index):
        case_id = f"OVO-RPT-{idx:03d}"
        precondition = "；".join(doc.preconditions) if doc.preconditions else "管理员登录"

        if "异常" in scene:
            steps_cell = format_numbered_cell(extract_abnormal_steps(doc))
            expected_cell = format_numbered_cell(["系统拦截非法或异常操作", "提示信息明确"])
        elif "边界" in scene:
            steps_cell = format_numbered_cell(extract_boundary_steps(doc))
            expected_cell = format_numbered_cell(["边界值处理符合需求", "系统无崩溃、无错误数据写入"])
        else:
            steps_cell = format_numbered_cell(doc.steps)
            expected_cell = format_numbered_cell(doc.expectations)

        rows.append(
            {
                "case_id": case_id,
                "system_name": system_name,
                "module": doc.module,
                "submodule": doc.submodule,
                "biz_point": biz_point,
                "role": role,
                "test_account": test_account,
                "region": region,
                "case_level": case_level,
                "precondition": precondition,
                "biz_rule_point": biz_rule_point,
                "steps": steps_cell,
                "expected": expected_cell,
                "test_result": "",
                "remark": "",
            }
        )

    return rows


def project_rows_by_mapping(
    internal_rows: list[dict[str, str]],
    fields_order: list[str],
    field_source: dict[str, str],
) -> list[list[str]]:
    """按字段映射把内部行投影为最终 Excel 列顺序。"""
    result: list[list[str]] = []
    for row in internal_rows:
        out_row: list[str] = []
        for field_key in fields_order:
            source_key = str(field_source[field_key])
            raw = str(row.get(source_key, ""))
            out_row.append(sanitize_excel_text(raw))
        result.append(out_row)
    return result


def save_excel(
    output_path: Path,
    sheet_name: str,
    columns: list[str],
    rows: list[list[str]],
) -> None:
    """写出 Excel 文件（第1行列头，后续为数据）。"""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(columns)

    for row in rows:
        ws.append(row)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main() -> None:
    """命令行入口。"""
    parser = argparse.ArgumentParser(description="根据 Markdown需求生成测试用例 Excel")
    parser.add_argument("--config", default="config/testcase_config.yaml", help="配置文件路径")
    parser.add_argument("--input", default=None, help="需求目录（覆盖配置）")
    parser.add_argument("--output", default=None, help="输出文件（覆盖配置）")
    args = parser.parse_args()

    project_root = Path(__file__).resolve().parent.parent
    config_path = (project_root / args.config).resolve()
    config = read_config(config_path)

    input_dir = project_root / (args.input or config["input_dir"])
    output_file = project_root / (args.output or config["output_file"])
    rule_file = project_root / config["rules_file"]
    mapping_file = project_root / config["field_mapping_file"]

    if not input_dir.exists():
        raise SystemExit(f"需求目录不存在: {input_dir}")

    mapping = read_field_mapping(mapping_file)
    fields_order = [str(x) for x in mapping["fields_order"]]
    field_headers = {str(k): str(v) for k, v in mapping["field_headers"].items()}
    field_source = {str(k): str(v) for k, v in mapping["field_source"].items()}

    columns = [field_headers[key] for key in fields_order]
    rule_lines = read_rules(rule_file)

    md_files = sorted(input_dir.glob("*.md"))
    md_files = [f for f in md_files if f.name.lower() != "readme.md"]
    pdf_files = sorted(input_dir.glob("*.pdf"))
    req_files = md_files + pdf_files
    if not req_files:
        raise SystemExit(f"未找到需求文件（.md/.pdf）: {input_dir}")

    internal_rows: list[dict[str, str]] = []
    case_counter = 1
    for req_file in req_files:
        doc = read_requirement(req_file)
        rows = build_internal_rows(doc, case_counter, config.get("defaults", {}), rule_lines)
        internal_rows.extend(rows)
        case_counter += len(rows)

    excel_rows = project_rows_by_mapping(internal_rows, fields_order, field_source)

    save_excel(
        output_path=output_file,
        sheet_name=str(config["sheet_name"]),
        columns=columns,
        rows=excel_rows,
    )

    print(f"已生成: {output_file}")
    print(f"用例数量: {len(excel_rows)}")


if __name__ == "__main__":
    main()
