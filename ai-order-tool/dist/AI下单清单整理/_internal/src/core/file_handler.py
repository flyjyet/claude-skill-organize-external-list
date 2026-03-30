"""文件处理器 - CAD文件复制和目录管理"""
import os
import shutil
from pathlib import Path
from typing import List, Set


def copy_cad_files(input_dir: str, output_dir: str, part_codes: List[str], cad_extensions: Set[str]) -> int:
    """复制CAD文件到输出目录"""
    copied = 0
    for filename in os.listdir(input_dir):
        file_path = os.path.join(input_dir, filename)
        if not os.path.isfile(file_path):
            continue

        ext = Path(filename).suffix.lower()
        if ext not in cad_extensions:
            continue

        name_without_ext = Path(filename).stem
        if any(code in name_without_ext for code in part_codes):
            try:
                shutil.copy2(file_path, os.path.join(output_dir, filename))
                copied += 1
            except Exception:
                pass

    return copied


def create_output_structure(base_path: str, date_prefix: str, excel_name: str) -> str:
    """创建输出目录结构"""
    output_path = os.path.join(base_path, '输出', f'{date_prefix} {excel_name}')
    os.makedirs(output_path, exist_ok=True)
    return output_path
