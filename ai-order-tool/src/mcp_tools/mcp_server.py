"""MCP Server for AI下单 system."""
import asyncio
from typing import Any
from mcp.server import Server
from mcp.types import Tool, TextContent
from .tools import validate_folder_tool, validate_excel_tool, process_order_tool, get_config_tool, convert_xls_tool

app = Server("ai-order-processor")

TOOLS = [
    Tool(
        name="validate_order_folder",
        description="验证下单文件夹结构和Excel文件名格式，检查项目名是否在允许列表中",
        inputSchema={
            "type": "object",
            "properties": {
                "folder_path": {
                    "type": "string",
                    "description": "文件夹绝对路径"
                }
            },
            "required": ["folder_path"]
        }
    ),
    Tool(
        name="validate_order_excel",
        description="验证Excel内容：必填字段、字符规则、数据格式、材质是否在常用列表中",
        inputSchema={
            "type": "object",
            "properties": {
                "excel_path": {
                    "type": "string",
                    "description": "Excel文件绝对路径"
                }
            },
            "required": ["excel_path"]
        }
    ),
    Tool(
        name="process_order_data",
        description="处理下单清单：按零件类别分类、生成输出Excel、复制CAD文件到对应目录",
        inputSchema={
            "type": "object",
            "properties": {
                "excel_path": {
                    "type": "string",
                    "description": "Excel文件绝对路径"
                },
                "quantity": {
                    "type": "number",
                    "description": "下单套数（默认1）"
                }
            },
            "required": ["excel_path"]
        }
    ),
    Tool(
        name="get_current_config",
        description="查看当前MCP服务器的配置信息，包括配置文件路径、业务规则、字段检查规则等",
        inputSchema={
            "type": "object",
            "properties": {},
            "required": []
        }
    ),
    Tool(
        name="convert_xls_to_xlsx",
        description="将.xls格式的Excel文件转换为.xlsx格式，返回转换后的文件路径",
        inputSchema={
            "type": "object",
            "properties": {
                "xls_path": {
                    "type": "string",
                    "description": ".xls文件的绝对路径"
                }
            },
            "required": ["xls_path"]
        }
    )
]

@app.list_tools()
async def list_tools() -> list[Tool]:
    return TOOLS

@app.call_tool()
async def call_tool(name: str, arguments: Any) -> list[TextContent]:
    try:
        if name == "validate_order_folder":
            return await validate_folder_tool(arguments)
        elif name == "validate_order_excel":
            return await validate_excel_tool(arguments)
        elif name == "process_order_data":
            return await process_order_tool(arguments)
        elif name == "get_current_config":
            return await get_config_tool(arguments)
        elif name == "convert_xls_to_xlsx":
            return await convert_xls_tool(arguments)
        else:
            return [TextContent(type="text", text=f"错误: 未知工具 {name}")]
    except FileNotFoundError as e:
        return [TextContent(type="text", text=f"错误: 文件不存在 - {e}")]
    except Exception as e:
        return [TextContent(type="text", text=f"错误: {str(e)}")]

async def main():
    from mcp.server.stdio import stdio_server
    async with stdio_server() as (read_stream, write_stream):
        await app.run(read_stream, write_stream, app.create_initialization_options())

if __name__ == "__main__":
    asyncio.run(main())
