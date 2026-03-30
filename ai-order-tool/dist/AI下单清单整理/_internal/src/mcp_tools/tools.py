"""MCP tool implementations - 业务逻辑适配层."""
import json
import os
from dataclasses import asdict
from typing import Any
from mcp.types import TextContent
from config.manager import get_config_manager
from config.defaults import ASSETS_DIR
from core.validator import validate_folder, validate_excel, _convert_xls_to_xlsx
from core.processor import process_excel_data


def _serialize(result) -> str:
    """将 dataclass 转为 JSON，处理特殊类型."""
    data = asdict(result)
    for key, value in data.items():
        if hasattr(value, '__fspath__'):
            data[key] = str(value)
        elif isinstance(value, dict):
            for k, v in value.items():
                if hasattr(v, '__dict__'):
                    value[k] = asdict(v)
    return json.dumps(data, ensure_ascii=False, indent=2)


def _ensure_xlsx(filepath: str) -> str:
    """如果是.xls文件则转换为.xlsx，否则直接返回原路径。"""
    if filepath.lower().endswith('.xls') and not filepath.lower().endswith('.xlsx'):
        return _convert_xls_to_xlsx(filepath)
    return filepath


async def validate_folder_tool(args: dict[str, Any]) -> list[TextContent]:
    """验证文件夹结构"""
    folder_path = args["folder_path"]

    config_mgr = get_config_manager()
    all_config = config_mgr.load_all_configs()

    result = validate_folder(folder_path, all_config['business'])

    return [TextContent(type="text", text=_serialize(result))]


async def validate_excel_tool(args: dict[str, Any]) -> list[TextContent]:
    """验证Excel内容"""
    excel_path = args["excel_path"]

    # 统一在入口处处理xls转换
    try:
        excel_path = _ensure_xlsx(excel_path)
    except Exception as e:
        return [TextContent(type="text", text=f"文件转换失败: {e}")]

    config_mgr = get_config_manager()
    all_config = config_mgr.load_all_configs()

    result = validate_excel(
        excel_path,
        all_config['user']['check_config'],
        all_config['categories'],
        all_config['business'],
        all_config['user']
    )

    return [TextContent(type="text", text=_serialize(result))]


async def process_order_tool(args: dict[str, Any]) -> list[TextContent]:
    """处理下单清单"""
    excel_path = args["excel_path"]
    quantity = args.get("quantity", 1)

    # 统一在入口处处理xls转换
    try:
        excel_path = _ensure_xlsx(excel_path)
    except Exception as e:
        return [TextContent(type="text", text=f"文件转换失败: {e}")]

    config_mgr = get_config_manager()
    all_config = config_mgr.load_all_configs()

    # 先验证Excel内容
    validation_result = validate_excel(
        excel_path,
        all_config['user']['check_config'],
        all_config['categories'],
        all_config['business'],
        all_config['user']
    )

    if not validation_result.passed:
        error_msg = "验证失败:\n" + "\n".join(validation_result.errors)
        return [TextContent(type="text", text=error_msg)]

    # 验证通过后再处理
    result = process_excel_data(excel_path, quantity, all_config)

    return [TextContent(type="text", text=_serialize(result))]


async def get_config_tool(args: dict[str, Any]) -> list[TextContent]:
    """查看当前配置"""
    config_mgr = get_config_manager()
    all_config = config_mgr.load_all_configs()

    config_info = {
        "配置文件路径": str(ASSETS_DIR),
        "环境变量ASSETS_DIR": os.environ.get("ASSETS_DIR", "未设置"),
        "有效项目名": all_config['business'].get('valid_projects', []),
        "常用材质": all_config['business'].get('common_materials', []),
        "CAD文件要求": all_config['business'].get('category_required_cad', {}),
        "字符类型定义": all_config['business'].get('char_classes', {}),
        "字段检查规则": all_config['business'].get('field_check_rules', {}),
        "输出命名配置": all_config['business'].get('output_naming', {}),
        "用户检查配置": all_config['user'].get('check_config', {})
    }

    return [TextContent(type="text", text=json.dumps(config_info, ensure_ascii=False, indent=2))]


async def convert_xls_tool(args: dict[str, Any]) -> list[TextContent]:
    """将.xls文件转换为.xlsx格式"""
    xls_path = args["xls_path"]

    if not os.path.isfile(xls_path):
        return [TextContent(type="text", text=f"错误: 文件不存在 - {xls_path}")]

    if not xls_path.lower().endswith('.xls'):
        return [TextContent(type="text", text=f"错误: 文件不是.xls格式 - {xls_path}")]

    try:
        from core.validator import _convert_xls_to_xlsx
        xlsx_path = _convert_xls_to_xlsx(xls_path)
        return [TextContent(type="text", text=json.dumps({
            "success": True,
            "原文件": xls_path,
            "转换后文件": xlsx_path
        }, ensure_ascii=False, indent=2))]
    except Exception as e:
        return [TextContent(type="text", text=f"转换失败: {e}")]
