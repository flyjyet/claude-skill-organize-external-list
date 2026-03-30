"""正则表达式和字符类工具"""
import re
from typing import Set


def build_pattern(char_classes: dict, forbidden_types: Set[str]) -> re.Pattern:
    """根据禁止的字符类型构建正则表达式（黑名单模式）"""
    if not forbidden_types:
        return re.compile(r'^.*$', re.DOTALL)  # 没有禁止项，允许所有（包括换行符）

    chars = "".join(char_classes[t] for t in char_classes if t in forbidden_types)
    return re.compile(rf'^[^{chars}]+$', re.DOTALL)  # 使用 [^...] 表示不包含这些字符


def build_qty_pattern() -> re.Pattern:
    """构建数量验证正则"""
    return re.compile(r'^\d+$')
