"""数据模型定义"""
from dataclasses import dataclass, field
from typing import List, Dict, Optional


@dataclass
class ValidationResult:
    """验证结果"""
    passed: bool
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    excel_path: Optional[str] = None
    project_name: Optional[str] = None


@dataclass
class CategoryResult:
    """类别处理结果"""
    count: int
    cad_files: int


@dataclass
class ProcessResult:
    """处理结果"""
    output_path: str
    categories: Dict[str, CategoryResult] = field(default_factory=dict)
