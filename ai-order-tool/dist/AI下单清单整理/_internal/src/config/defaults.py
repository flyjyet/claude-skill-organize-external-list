"""默认配置常量"""
from pathlib import Path
import sys
import os

# 路径配置 - 优先使用环境变量指定的路径
if os.environ.get("ASSETS_DIR"):
    ASSETS_DIR = Path(os.environ["ASSETS_DIR"])
elif getattr(sys, 'frozen', False):
    ASSETS_DIR = Path(sys.executable).parent / "config"
else:
    ASSETS_DIR = Path(__file__).parent.parent.parent / "config"

CONFIG_FILE = ASSETS_DIR.parent / "config.json" if getattr(sys, 'frozen', False) else Path(__file__).parent.parent.parent / "config.json"

DEFAULT_INPUT_TEMPLATE = ASSETS_DIR / "input_template.xlsx"
DEFAULT_OUTPUT_TEMPLATE = ASSETS_DIR / "output_template.xlsx"

# 默认用户配置
DEFAULT_USER_CONFIG = {
    "input_template": "config/input_template.xlsx",
    "output_template": "config/output_template.xlsx",
    "category_file": "config/categories.json",
    "theme": "litera",
    "check_config": {
        "名称": [],
        "编号": [],
        "材质": [],
    }
}

# 默认零件类别映射
DEFAULT_CATEGORY_MAP = {
    "机加工": "机加工",
    "钣金件": "钣金",
    "塑料件": "塑料件",
    "外购件": "外购件",
}
