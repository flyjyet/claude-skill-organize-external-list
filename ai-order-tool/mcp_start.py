"""MCP Server 启动脚本 - 设置正确的 Python 路径"""
import sys
import os
from pathlib import Path

# 将 src 目录添加到 Python 路径
project_root = Path(__file__).parent
src_path = project_root / "src"
sys.path.insert(0, str(src_path))

# 设置配置目录为打包目录的config（如果存在）
dist_assets = project_root / "dist" / "AI下单清单整理" / "config"
if dist_assets.exists():
    os.environ["ASSETS_DIR"] = str(dist_assets)

# 启动 MCP Server
from mcp_tools.mcp_server import main
import asyncio

if __name__ == "__main__":
    asyncio.run(main())
