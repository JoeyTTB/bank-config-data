#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Fill 银行渠道配置数据模板.xlsx from a standard bank configuration JSON file."""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path
from typing import Any

try:
    import openpyxl
except ImportError:
    print("缺少依赖 openpyxl，请执行: pip install -r scripts/requirements.txt", file=sys.stderr)
    sys.exit(1)


SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATE = SKILL_ROOT / "templates" / "银行渠道配置数据模板.xlsx"
SKIP_SHEETS = {"限流配置"}
FIELD_MAPPING_EXTRA_FIELDS = {"direction", "source"}
FIELD_MAPPING_VALUE_METHODS = {"平台字段", "固定值", "配置参数", "无平台字段"}
FIELD_MAPPING_SOURCE_FIELDS = ("platformFieldCode", "fixedValue", "parameterCode")
FIELD_MAPPING_PROTECTED_FIELDS = (
    "parameterExpression", "functionCode", "expression", "sequenceRule", "contextParameter",
)
FIELD_PATH_PATTERN = re.compile(
    r"^[A-Za-z_][A-Za-z0-9_]*(?:\[\])?(?:\.[A-Za-z_][A-Za-z0-9_]*(?:\[\])?)*$"
)
NON_FIELD_LOGIC_KINDS = {
    "derivedValue", "contextBackfill", "conditionalFallback", "serviceState", "postProcessing",
}
ENTITY_NAMES = {
    "standardRequest", "customRequest", "customResponse", "standardResponse",
    "requestContext", "serviceState",
}
ROOT_FIELDS = {
    "channelInfo", "directScenes", "bankInstructions", "instructionGroups", "instructionRoutes",
    "configurationParameters", "enumDictionaries", "responseCodes", "fieldMappings",
    "certificateConfigurations", "rateLimits", "metadata",
}

# Sheet name -> (first writable row, ordered JSON record fields, expected header row).
TABLE_SPECS: dict[str, tuple[int, tuple[str, ...], int]] = {
    "直联场景": (2, ("directSceneCode", "directSceneName", "bankInstructionCode", "bankInstructionName"), 1),
    "银行指令": (
        3,
        (
            "instructionCode", "instructionName", "instructionVersion", "instructionPath", "status",
            "batchSize", "timeSpanDays", "encrypted", "delayedPayment", "scheduledPayment",
        ),
        2,
    ),
    "银行指令组": (2, ("instructionCode", "nextInstructionCode", "precondition", "interval", "maxRetryInterval", "status"), 1),
    "银行指令路由": (2, ("businessType", "routeCondition", "priority", "instructionCode"), 1),
    "银行配置参数": (3, ("parameterGroup", "parameterType", "parameterCode", "parameterName", "description", "defaultValue", "dropdownOptions"), 2),
    "银行枚举字典": (2, ("dictionaryGroup", "bankDictionaryCode", "bankDictionaryName", "platformDictionaryCode", "platformDictionaryName"), 1),
    "银行响应码": (2, ("instructionCode", "communicationResponseCode", "gatewayResponseCode", "batchResponseCode", "detailResponseCode", "bankDescription", "platformResponseCode", "platformDescription"), 1),
    "字段映射": (2, ("businessType", "instructionCode", "fieldCode", "defaultValue", "format", "dataType", "valueMethod", "platformFieldCode", "fixedValue", "parameterCode", "parameterExpression", "functionCode", "expression", "sequenceRule", "contextParameter"), 1),
    "银行证书配置": (2, ("fieldCode", "fieldName", "description", "certificateUsage", "materialType", "supportedFormats", "required", "passwordRequired", "passwordField", "validateKeyCertificate", "certificateField", "validityRequired"), 1),
}

EXPECTED_HEADERS: dict[str, tuple[str, ...]] = {
    "直联场景": ("直联场景代码", "直联场景名称", "银行指令代码", "银行指令名称"),
    "银行指令": ("指令代码", "指令名称", "指令版本", "指令路径", "状态", "批次大小", "时间跨度（天）", "是否加密", "支持延迟支付", "支持预约支付"),
    "银行指令组": ("指令代码", "下一步指令代码", "前置条件", "间隔时间（递进）", "最大重试间隔", "状态"),
    "银行指令路由": ("业务类型", "路由条件", "优先级", "指令代码"),
    "银行配置参数": ("参数分组", "参数类型", "参数代码", "参数名称", "参数说明", "参数默认值", "参数下拉选项"),
    "银行枚举字典": ("枚举字典分组", "银行枚举字典代码", "银行枚举字典名称", "平台枚举字典代码", "平台枚举字典名称"),
    "银行响应码": ("指令代码", "银行通讯响应码", "银行网关响应码", "银行批次响应码", "银行明细响应码", "银行响应码描述", "平台响应码", "平台响应码描述"),
    "字段映射": ("业务类型", "指令代码", "字段代码", "字段默认值", "字段格式", "字段数据类型", "取值方式", "平台字段代码", "固定值", "配置参数代码", "配置参数表达式", "函数代码", "表达式", "序号规则", "上下文参数"),
    "银行证书配置": ("字段代码", "字段名称", "字段说明", "证书使用类型", "材料类型", "支持格式", "是否必填", "是否需要密码", "关联密码字段", "是否校验私钥与证书匹配", "关联证书字段", "是否必填有效期"),
}


def text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def load_summary(path: Path) -> dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"JSON 格式错误: {exc}") from exc
    if not isinstance(data, dict):
        raise ValueError("JSON 根节点必须是对象")
    return data


def rows(summary: dict[str, Any], key: str) -> list[dict[str, Any]]:
    value = summary.get(key, [])
    return value if isinstance(value, list) else []


def validate_field_path(value: Any, location: str, errors: list[str]) -> str:
    path = text(value)
    if not path:
        errors.append(f"{location} 不能为空")
    elif not FIELD_PATH_PATTERN.fullmatch(path):
        errors.append(f"{location} 必须是真实实体字段路径，不能是 Java 变量、表达式或构造名称: {path}")
    return path


def validate_evidence(value: Any, location: str, errors: list[str]) -> None:
    if not isinstance(value, list) or not value:
        errors.append(f"{location} 必须是非空字符串数组")
        return
    for index, item in enumerate(value):
        if not isinstance(item, str) or not item.strip():
            errors.append(f"{location}[{index}] 必须是非空字符串")


def validate_entity_field_ref(
    value: Any, location: str, errors: list[str], *, expected_entity: str | None = None,
) -> None:
    if not isinstance(value, dict):
        errors.append(f"{location} 必须是包含 entity、fieldCode 的对象")
        return
    unknown = set(value) - {"entity", "fieldCode"}
    if unknown:
        errors.append(f"{location} 包含未知字段: {', '.join(sorted(unknown))}")
    entity = text(value.get("entity"))
    if entity not in ENTITY_NAMES:
        errors.append(f"{location}.entity 不支持: {entity}")
    elif expected_entity and entity != expected_entity:
        errors.append(f"{location}.entity 必须是 {expected_entity}")
    validate_field_path(value.get("fieldCode"), f"{location}.fieldCode", errors)


def validate_summary(summary: dict[str, Any]) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    unknown_root = set(summary) - ROOT_FIELDS
    if unknown_root:
        errors.append(f"JSON 根节点包含未知字段: {', '.join(sorted(unknown_root))}")
    channel = summary.get("channelInfo")
    if not isinstance(channel, dict):
        errors.append("JSON 缺少 channelInfo 对象")
    else:
        unknown = set(channel) - {"bankCode", "bankName", "bankChannelCode", "bankChannelName", "integrationMethod", "communicationMode"}
        if unknown:
            errors.append(f"channelInfo 包含未知字段: {', '.join(sorted(unknown))}")
        for field in ("bankCode", "bankName", "bankChannelCode", "bankChannelName", "integrationMethod", "communicationMode"):
            if not text(channel.get(field)):
                errors.append(f"channelInfo.{field} 不能为空")

    json_key_by_sheet = {
        "直联场景": "directScenes", "银行指令": "bankInstructions", "银行指令组": "instructionGroups",
        "银行指令路由": "instructionRoutes", "银行配置参数": "configurationParameters",
        "银行枚举字典": "enumDictionaries", "银行响应码": "responseCodes", "字段映射": "fieldMappings",
        "银行证书配置": "certificateConfigurations",
    }
    for sheet, (_, fields, _) in TABLE_SPECS.items():
        key = json_key_by_sheet[sheet]
        value = summary.get(key, [])
        if not isinstance(value, list):
            errors.append(f"{key} 必须是数组")
            continue
        for index, record in enumerate(value):
            if not isinstance(record, dict):
                errors.append(f"{key}[{index}] 必须是对象")
                continue
            allowed_fields = set(fields)
            if sheet == "字段映射":
                allowed_fields.update(FIELD_MAPPING_EXTRA_FIELDS)
            unknown = set(record) - allowed_fields
            if unknown:
                errors.append(f"{key}[{index}] 包含未知字段: {', '.join(sorted(unknown))}")

    rate_limits = summary.get("rateLimits", [])
    if not isinstance(rate_limits, list):
        errors.append("rateLimits 必须是数组")

    instruction_codes = {text(item.get("instructionCode")) for item in rows(summary, "bankInstructions") if text(item.get("instructionCode"))}
    if len(instruction_codes) != len([item for item in rows(summary, "bankInstructions") if text(item.get("instructionCode"))]):
        errors.append("bankInstructions.instructionCode 存在重复值")
    for key, field in (("directScenes", "bankInstructionCode"), ("instructionGroups", "instructionCode"), ("instructionGroups", "nextInstructionCode"), ("instructionRoutes", "instructionCode"), ("responseCodes", "instructionCode"), ("fieldMappings", "instructionCode")):
        for index, item in enumerate(rows(summary, key)):
            code = text(item.get(field))
            if code and code not in instruction_codes:
                errors.append(f"{key}[{index}].{field} 未在 bankInstructions 中定义: {code}")

    parameter_codes = {text(item.get("parameterCode")) for item in rows(summary, "configurationParameters") if text(item.get("parameterCode"))}
    route_pairs = {
        (text(item.get("businessType")), text(item.get("instructionCode")))
        for item in rows(summary, "instructionRoutes")
        if text(item.get("businessType")) and text(item.get("instructionCode"))
    }
    covered_directions: dict[tuple[str, str], set[str]] = {}
    seen_mappings: set[tuple[str, ...]] = set()
    for index, item in enumerate(rows(summary, "fieldMappings")):
        prefix = f"fieldMappings[{index}]"
        business_type = text(item.get("businessType"))
        instruction_code = text(item.get("instructionCode"))
        field_code = text(item.get("fieldCode"))
        direction = text(item.get("direction"))
        value_method = text(item.get("valueMethod"))
        platform_field = text(item.get("platformFieldCode"))
        pair = (business_type, instruction_code)

        if not business_type or not instruction_code or not field_code:
            errors.append(f"{prefix} 的 businessType、instructionCode、fieldCode 不能为空")
        elif not FIELD_PATH_PATTERN.fullmatch(field_code):
            errors.append(f"{prefix}.fieldCode 必须是银行渠道自定义请求/响应实体的真实字段路径: {field_code}")
        if direction not in {"request", "response"}:
            errors.append(f"{prefix}.direction 必须是 request 或 response")
        elif business_type and instruction_code:
            covered_directions.setdefault(pair, set()).add(direction)
        if pair not in route_pairs:
            errors.append(f"{prefix} 未找到对应银行指令路由: {business_type}/{instruction_code}")
        if value_method not in FIELD_MAPPING_VALUE_METHODS:
            errors.append(f"{prefix}.valueMethod 不支持: {value_method}")
        elif value_method == "平台字段" and not platform_field:
            errors.append(f"{prefix} 取值方式为平台字段时 platformFieldCode 不能为空")
        elif value_method == "固定值" and not text(item.get("fixedValue")):
            errors.append(f"{prefix} 取值方式为固定值时 fixedValue 不能为空")
        elif value_method == "配置参数" and not text(item.get("parameterCode")):
            errors.append(f"{prefix} 取值方式为配置参数时 parameterCode 不能为空")
        elif value_method == "无平台字段" and any(text(item.get(field)) for field in FIELD_MAPPING_SOURCE_FIELDS):
            errors.append(f"{prefix} 取值方式为无平台字段时所有来源列必须为空")

        populated_sources = [field for field in FIELD_MAPPING_SOURCE_FIELDS if text(item.get(field))]
        if len(populated_sources) > 1:
            errors.append(f"{prefix} 来源列互斥，只能填写一列: {', '.join(populated_sources)}")
        if platform_field and not FIELD_PATH_PATTERN.fullmatch(platform_field):
            errors.append(f"{prefix}.platformFieldCode 必须是平台标准请求/响应实体的真实字段路径: {platform_field}")
        populated_protected = [field for field in FIELD_MAPPING_PROTECTED_FIELDS if text(item.get(field))]
        if populated_protected:
            errors.append(f"{prefix} 保留列当前必须为空: {', '.join(populated_protected)}")

        writable_fields = TABLE_SPECS["字段映射"][1]
        mapping_key = tuple(text(item.get(field)) for field in writable_fields) + (direction,)
        if mapping_key in seen_mappings:
            errors.append(f"{prefix} 存在 15 个可写字段及 direction 均相同的重复字段映射")
        seen_mappings.add(mapping_key)

        code = text(item.get("parameterCode"))
        if code and code not in parameter_codes:
            errors.append(f"{prefix}.parameterCode 未在 configurationParameters 中定义: {code}")
    metadata = summary.get("metadata", {})
    coverage_exceptions: set[tuple[str, str, str]] = set()
    if not isinstance(metadata, dict):
        errors.append("metadata 必须是对象")
        metadata = {}
    else:
        metadata_fields = {
            "sources", "openQuestions", "sourceConflicts", "nonFieldMappingLogic",
            "fieldMappingCoverageExceptions",
        }
        unknown = set(metadata) - metadata_fields
        if unknown:
            errors.append(f"metadata 包含未知字段: {', '.join(sorted(unknown))}")
        sources = metadata.get("sources", {})
        if not isinstance(sources, dict):
            errors.append("metadata.sources 必须是对象")
        else:
            unknown = set(sources) - {"documents", "sql", "codePaths"}
            if unknown:
                errors.append(f"metadata.sources 包含未知字段: {', '.join(sorted(unknown))}")
            for key in ("documents", "sql", "codePaths"):
                if key in sources and not isinstance(sources[key], list):
                    errors.append(f"metadata.sources.{key} 必须是数组")
        for key in ("openQuestions", "sourceConflicts"):
            if key in metadata and not isinstance(metadata[key], list):
                errors.append(f"metadata.{key} 必须是数组")

        logic_items = metadata.get("nonFieldMappingLogic", [])
        if not isinstance(logic_items, list):
            errors.append("metadata.nonFieldMappingLogic 必须是数组")
        else:
            logic_fields = {"kind", "businessType", "instructionCode", "direction", "target", "sources", "note", "evidence"}
            for index, item in enumerate(logic_items):
                prefix = f"metadata.nonFieldMappingLogic[{index}]"
                if not isinstance(item, dict):
                    errors.append(f"{prefix} 必须是对象")
                    continue
                unknown = set(item) - logic_fields
                if unknown:
                    errors.append(f"{prefix} 包含未知字段: {', '.join(sorted(unknown))}")
                missing = logic_fields - set(item)
                if missing:
                    errors.append(f"{prefix} 缺少字段: {', '.join(sorted(missing))}")
                kind = text(item.get("kind"))
                if kind not in NON_FIELD_LOGIC_KINDS:
                    errors.append(f"{prefix}.kind 不支持: {kind}")
                business_type = text(item.get("businessType"))
                instruction_code = text(item.get("instructionCode"))
                direction = text(item.get("direction"))
                if (business_type, instruction_code) not in route_pairs:
                    errors.append(f"{prefix} 未找到对应银行指令路由: {business_type}/{instruction_code}")
                if direction not in {"request", "response"}:
                    errors.append(f"{prefix}.direction 必须是 request 或 response")
                expected_target = {"request": "customRequest", "response": "standardResponse"}.get(direction)
                validate_entity_field_ref(item.get("target"), f"{prefix}.target", errors, expected_entity=expected_target)
                source_refs = item.get("sources")
                if not isinstance(source_refs, list) or not source_refs:
                    errors.append(f"{prefix}.sources 必须是非空数组")
                else:
                    for source_index, source in enumerate(source_refs):
                        validate_entity_field_ref(source, f"{prefix}.sources[{source_index}]", errors)
                if not text(item.get("note")):
                    errors.append(f"{prefix}.note 不能为空")
                validate_evidence(item.get("evidence"), f"{prefix}.evidence", errors)

        exception_items = metadata.get("fieldMappingCoverageExceptions", [])
        if not isinstance(exception_items, list):
            errors.append("metadata.fieldMappingCoverageExceptions 必须是数组")
        else:
            exception_fields = {"businessType", "instructionCode", "direction", "note", "evidence"}
            for index, item in enumerate(exception_items):
                prefix = f"metadata.fieldMappingCoverageExceptions[{index}]"
                if not isinstance(item, dict):
                    errors.append(f"{prefix} 必须是对象")
                    continue
                unknown = set(item) - exception_fields
                if unknown:
                    errors.append(f"{prefix} 包含未知字段: {', '.join(sorted(unknown))}")
                missing = exception_fields - set(item)
                if missing:
                    errors.append(f"{prefix} 缺少字段: {', '.join(sorted(missing))}")
                business_type = text(item.get("businessType"))
                instruction_code = text(item.get("instructionCode"))
                direction = text(item.get("direction"))
                if (business_type, instruction_code) not in route_pairs:
                    errors.append(f"{prefix} 未找到对应银行指令路由: {business_type}/{instruction_code}")
                if direction not in {"request", "response"}:
                    errors.append(f"{prefix}.direction 必须是 request 或 response")
                if not text(item.get("note")):
                    errors.append(f"{prefix}.note 不能为空")
                validate_evidence(item.get("evidence"), f"{prefix}.evidence", errors)
                exception_key = (business_type, instruction_code, direction)
                if exception_key in coverage_exceptions:
                    errors.append(f"{prefix} 存在重复覆盖例外")
                coverage_exceptions.add(exception_key)

    for pair in sorted(route_pairs):
        missing_directions = {"request", "response"} - covered_directions.get(pair, set())
        unexplained = {direction for direction in missing_directions if (*pair, direction) not in coverage_exceptions}
        if unexplained:
            errors.append(
                f"字段映射未完整覆盖路由 {pair[0]}/{pair[1]}，缺少: {', '.join(sorted(unexplained))}"
            )
    for business_type, instruction_code, direction in sorted(coverage_exceptions):
        if direction in covered_directions.get((business_type, instruction_code), set()):
            errors.append(
                f"字段映射覆盖例外不适用于已有方向: {business_type}/{instruction_code}/{direction}"
            )
    for index, item in enumerate(rows(summary, "configurationParameters")):
        options = text(item.get("dropdownOptions"))
        if options and ":" not in options:
            warnings.append(f"configurationParameters[{index}].dropdownOptions 建议使用 代码:名称 格式")

    if rows(summary, "rateLimits"):
        warnings.append("rateLimits 不会写入：模板的 限流配置 Sheet 未定义列结构，且本 skill 默认不填限流")
    return errors, warnings


def check_template(template: Path) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    if not template.exists():
        return [f"主模板不存在: {template}"], warnings
    try:
        workbook = openpyxl.load_workbook(template, read_only=True, data_only=False)
    except Exception as exc:
        return [f"无法打开主模板: {exc}"], warnings
    required_sheets = {"渠道信息", "限流配置", *TABLE_SPECS}
    missing = required_sheets - set(workbook.sheetnames)
    if missing:
        errors.append(f"模板缺少 Sheet: {', '.join(sorted(missing))}")
    if "渠道信息" in workbook.sheetnames:
        ws = workbook["渠道信息"]
        expected_labels = ("银行代码", "银行名称", "银行渠道代码", "银行渠道名称", "对接方式", "通讯模式")
        actual_labels = tuple(text(ws.cell(row=row, column=1).value) for row in range(1, 7))
        if actual_labels != expected_labels:
            errors.append(f"渠道信息 A1:A6 标签不匹配: {actual_labels}")
    for sheet, (_, _, header_row) in TABLE_SPECS.items():
        if sheet not in workbook.sheetnames:
            continue
        ws = workbook[sheet]
        expected = EXPECTED_HEADERS[sheet]
        actual = tuple(text(ws.cell(row=header_row, column=column).value) for column in range(1, len(expected) + 1))
        if actual != expected:
            errors.append(f"{sheet} 第 {header_row} 行表头不匹配: {actual}")
    if "限流配置" in workbook.sheetnames and any(cell.value is not None for row in workbook["限流配置"].iter_rows() for cell in row):
        warnings.append("限流配置 Sheet 已有内容，但本 skill 仍按约定不填充该 Sheet")
    workbook.close()
    return errors, warnings


def print_report(passed: bool, errors: list[str], warnings: list[str]) -> None:
    print("=" * 60)
    print("模板 × 脚本 × JSON 兼容性检查")
    print("=" * 60)
    print("结果: 通过，可执行填充" if passed else "结果: 未通过，须先修复问题")
    for title, items in (("错误", errors), ("警告", warnings)):
        if items:
            print(f"\n{title}:")
            for item in items:
                print(f"  - {item}")
    print("=" * 60)


def write_channel_info(ws, info: dict[str, Any]) -> None:
    for row, field in enumerate(("bankCode", "bankName", "bankChannelCode", "bankChannelName", "integrationMethod", "communicationMode"), 1):
        ws.cell(row=row, column=2, value=text(info.get(field)))


def write_table(ws, records: list[dict[str, Any]], start_row: int, fields: tuple[str, ...]) -> None:
    for row_index, record in enumerate(records, start_row):
        for column, field in enumerate(fields, 1):
            ws.cell(row=row_index, column=column, value=text(record.get(field)))


def build_workbook(summary: dict[str, Any], template: Path, output: Path) -> None:
    shutil.copy(template, output)
    workbook = openpyxl.load_workbook(output)
    write_channel_info(workbook["渠道信息"], summary["channelInfo"])
    json_key_by_sheet = {
        "直联场景": "directScenes", "银行指令": "bankInstructions", "银行指令组": "instructionGroups",
        "银行指令路由": "instructionRoutes", "银行配置参数": "configurationParameters",
        "银行枚举字典": "enumDictionaries", "银行响应码": "responseCodes", "字段映射": "fieldMappings",
        "银行证书配置": "certificateConfigurations",
    }
    for sheet, (start_row, fields, _) in TABLE_SPECS.items():
        write_table(workbook[sheet], rows(summary, json_key_by_sheet[sheet]), start_row, fields)
    workbook.save(output)
    workbook.close()


def validate_output(output: Path, summary: dict[str, Any]) -> list[str]:
    errors: list[str] = []
    workbook = openpyxl.load_workbook(output, read_only=True, data_only=False)
    channel = summary["channelInfo"]
    for row, field in enumerate(("bankCode", "bankName", "bankChannelCode", "bankChannelName", "integrationMethod", "communicationMode"), 1):
        if text(workbook["渠道信息"].cell(row=row, column=2).value) != text(channel.get(field)):
            errors.append(f"渠道信息 B{row} 写入值不匹配")
    json_key_by_sheet = {
        "直联场景": "directScenes", "银行指令": "bankInstructions", "银行指令组": "instructionGroups",
        "银行指令路由": "instructionRoutes", "银行配置参数": "configurationParameters",
        "银行枚举字典": "enumDictionaries", "银行响应码": "responseCodes", "字段映射": "fieldMappings",
        "银行证书配置": "certificateConfigurations",
    }
    for sheet, (start_row, fields, _) in TABLE_SPECS.items():
        records = rows(summary, json_key_by_sheet[sheet])
        for index, record in enumerate(records):
            for column, field in enumerate(fields, 1):
                actual = text(workbook[sheet].cell(row=start_row + index, column=column).value)
                if actual != text(record.get(field)):
                    errors.append(f"{sheet}!R{start_row + index}C{column} 写入值不匹配")
    workbook.close()
    return errors


def default_output(summary: dict[str, Any], json_path: Path) -> Path:
    info = summary.get("channelInfo", {})
    return json_path.parent / f"{text(info.get('bankName')) or '银行'}-{text(info.get('bankChannelCode')) or '渠道'}-配置数据.xlsx"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="从标准 JSON 填充银行渠道配置数据模板")
    parser.add_argument("--json", "-j", required=True, help="银行配置数据汇总 JSON")
    parser.add_argument("--output", "-o", help="输出 Excel 路径")
    parser.add_argument("--template", "-t", default=str(DEFAULT_TEMPLATE), help="主模板路径")
    parser.add_argument("--check", action="store_true", help="仅检查模板和 JSON，不生成 Excel")
    parser.add_argument("--validate", action="store_true", help="填充后重新读取并校验写入值")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    json_path = Path(args.json).expanduser().resolve()
    template = Path(args.template).expanduser().resolve()
    if not json_path.exists():
        print(f"JSON 不存在: {json_path}", file=sys.stderr)
        return 1
    try:
        summary = load_summary(json_path)
    except ValueError as exc:
        print(exc, file=sys.stderr)
        return 1
    template_errors, template_warnings = check_template(template)
    json_errors, json_warnings = validate_summary(summary)
    errors = template_errors + json_errors
    warnings = template_warnings + json_warnings
    if args.check:
        print_report(not errors, errors, warnings)
        return 0 if not errors else 1
    if errors:
        print_report(False, errors, warnings)
        return 1
    for warning in warnings:
        print(f"警告: {warning}", file=sys.stderr)
    output = Path(args.output).expanduser().resolve() if args.output else default_output(summary, json_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    build_workbook(summary, template, output)
    print(f"已生成 Excel: {output}")
    if args.validate:
        validation_errors = validate_output(output, summary)
        if validation_errors:
            print("填充校验失败:", file=sys.stderr)
            for error in validation_errors:
                print(f"  - {error}", file=sys.stderr)
            return 2
        print("填充校验通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
