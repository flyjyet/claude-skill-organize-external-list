"""配置管理器 - 统一加载和管理所有配置"""
import json
from pathlib import Path
from typing import Dict, Any
from .defaults import (
    ASSETS_DIR, CONFIG_FILE, DEFAULT_USER_CONFIG, DEFAULT_CATEGORY_MAP
)


class ConfigManager:
    """配置管理器"""

    def __init__(self):
        self._user_config = None
        self._business_rules = None
        self._ui_theme = None
        self._category_map = None

    def load_all_configs(self) -> Dict[str, Any]:
        """加载所有配置"""
        # 清除缓存，强制重新加载
        self._user_config = None
        self._business_rules = None
        self._ui_theme = None
        self._category_map = None

        return {
            'user': self.get_user_config(),
            'business': self.get_business_rules(),
            'theme': self.get_ui_theme(),
            'categories': self.get_category_map()
        }

    def get_user_config(self) -> dict:
        """获取用户配置"""
        if self._user_config is None:
            self._user_config = self._load_user_config()
        return self._user_config

    def get_business_rules(self) -> dict:
        """获取业务规则配置"""
        if self._business_rules is None:
            self._business_rules = self._load_json(ASSETS_DIR / "business_rules.json", {})
        return self._business_rules

    def get_ui_theme(self) -> dict:
        """获取UI主题配置"""
        if self._ui_theme is None:
            self._ui_theme = self._load_json(ASSETS_DIR / "ui_theme.json", {})
        return self._ui_theme

    def get_category_map(self) -> dict:
        """获取零件类别映射"""
        if self._category_map is None:
            user_cfg = self.get_user_config()
            cat_file = self.resolve_path(user_cfg.get("category_file", "assets/categories.json"))
            self._category_map = self._load_json(cat_file, DEFAULT_CATEGORY_MAP)
        return self._category_map

    def save_user_config(self, cfg: dict):
        """保存用户配置"""
        CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        self._user_config = cfg

    def resolve_path(self, rel_or_abs: str) -> Path:
        """解析路径：assets/xxx → 绝对路径"""
        p = Path(rel_or_abs)
        if p.is_absolute():
            return p
        return ASSETS_DIR / p.name

    def _load_user_config(self) -> dict:
        """加载用户配置，缺失字段用默认值补齐"""
        if CONFIG_FILE.exists():
            try:
                with open(CONFIG_FILE, encoding="utf-8") as f:
                    data = json.load(f)
                for k, v in DEFAULT_USER_CONFIG.items():
                    data.setdefault(k, v)
                return data
            except Exception:
                pass
        return dict(DEFAULT_USER_CONFIG)

    def _load_json(self, path: Path, default: Any) -> Any:
        """加载JSON文件，失败返回默认值"""
        try:
            with open(path, encoding="utf-8") as f:
                data = json.load(f)
            return data if data else default
        except Exception:
            return default


# 全局单例
_config_manager = ConfigManager()

def get_config_manager() -> ConfigManager:
    """获取配置管理器单例"""
    return _config_manager
