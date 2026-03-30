"""主题管理器 - 统一管理UI样式"""
from typing import Tuple


class ThemeManager:
    """主题管理器"""

    def __init__(self, theme_config: dict):
        self.config = theme_config

    def get_font(self, name: str) -> Tuple:
        """获取字体配置"""
        return tuple(self.config.get('fonts', {}).get(name, ['微软雅黑', 10]))

    def get_color(self, name: str) -> str:
        """获取颜色"""
        return self.config.get('colors', {}).get(name, '#000000')

    def get_size(self, name: str) -> int:
        """获取尺寸"""
        return self.config.get('sizes', {}).get(name, 10)

    def get_theme_name(self) -> str:
        """获取主题名称"""
        return self.config.get('theme_name', 'litera')

    def get_app_title(self) -> str:
        """获取应用标题"""
        return self.config.get('app_title', '应用')

    def apply_log_tags(self, text_widget):
        """应用日志标签样式"""
        text_widget.tag_config("ok", foreground=self.get_color('success'))
        text_widget.tag_config("err", foreground=self.get_color('error'))
        text_widget.tag_config("warn", foreground=self.get_color('warning'))
        text_widget.tag_config("head", foreground=self.get_color('info'), font=self.get_font('heading'))
