"""
Excel 下单清单检查工具
用法: python check_excel.py <excel文件路径>
输出: JSON 格式的检查结果
"""

import sys
import json
import re
import openpyxl
from pathlib import Path

COMMON_MATERIALS = {"6061", "SUS304", "POM", "45", "PEEK", "ABS"}
PART_CATEGORIES = {"机加工", "钣金件", "塑料件", "外购件"}
CODE_PATTERN = re.compile(r'^[A-Za-z0-9\-\+×\.]+$')
QTY_PATTERN = re.compile(r'^\d+$')
MATERIAL_PATTERN = re.compile(r'^[A-Za-z0-9]+(-[A-Za-z0-9]+)?( [A-Za-z0-9/T]+)?$')


def load_template_headers():
    script_dir = Path(__file__).parent
    template_path = script_dir.parent / "assets" / "input_template.xlsx"
    wb = openpyxl.load_workbook(template_path, data_only=True)
    ws = wb.active
    return [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]


def check_excel(filepath):
    errors = []
    warnings = []

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        return {"passed": False, "errors": [f"无法读取文件：{e}"], "warnings": []}

    ws = wb.active

    # 获取用户文件表头
    actual_headers = [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]
    user_num_cols = len(actual_headers)

    # 找到列索引
    col_map = {actual_headers[i]: i + 1 for i in range(user_num_cols) if actual_headers[i]}

    # 检查必需列
    required_cols = ["项目号", "名称", "编号", "数量", "材质", "备注"]
    for col_name in required_cols:
        if col_name not in col_map:
            errors.append(f'缺少必需列："{col_name}"')

    if errors:
        return {"passed": False, "errors": errors, "warnings": warnings}

    remark_col = col_map.get("备注")
    material_col = col_map.get("材质")
    surface_col = col_map.get("表面处理")
    code_col = col_map.get("编号")
    qty_col = col_map.get("数量")

    # 检查数据行
    for row in range(2, ws.max_row + 1):
        values = {col: ws.cell(row, col).value for col in range(1, user_num_cols + 1)}

        # 跳过完全空行
        if all(v is None or str(v).strip() == "" for v in values.values()):
            continue

        # 只有项目号的行是合法的
        non_empty = [col for col in range(2, user_num_cols + 1) if values.get(col) and str(values[col]).strip()]
        if not non_empty:
            continue

        row_label = f"第{row}行"
        remark = str(values[remark_col]).strip() if remark_col and values.get(remark_col) else ""

        # 1. 必填检查
        for col_name, col_idx in col_map.items():
            if col_idx == 1:  # 项目号列跳过
                continue
            val = values.get(col_idx)
            # 外购件的材质和表面处理可以为空
            if (col_idx == material_col or col_idx == surface_col) and '外购件' in remark:
                continue
            if val is None or str(val).strip() == "":
                errors.append(f"{row_label} · 第{col_idx}列（{col_name}）：不能为空")

        # 2. 编号检查
        if code_col:
            code = str(values[code_col]).strip() if values[code_col] is not None else ""
            if code and not CODE_PATTERN.match(code):
                errors.append(f'{row_label} · 第{code_col}列（编号）："{code}" 含有非法字符，只允许英文、数字、-、+、×、.')

        # 3. 数量检查
        if qty_col:
            qty = str(values[qty_col]).strip() if values[qty_col] is not None else ""
            if qty and not QTY_PATTERN.match(qty):
                errors.append(f'{row_label} · 第{qty_col}列（数量）："{qty}" 应为纯阿拉伯数字整数')

        # 4. 材质检查
        if material_col:
            mat = str(values[material_col]).strip() if values[material_col] is not None else ""
            if mat:
                if not MATERIAL_PATTERN.match(mat):
                    errors.append(f'{row_label} · 第{material_col}列（材质）："{mat}" 格式不符，应为：牌号 / 牌号-等级 / 牌号-等级 标准号')
                else:
                    base = re.split(r'[-\s]', mat)[0]
                    if base not in COMMON_MATERIALS:
                        warnings.append(f'{row_label} · 第{material_col}列（材质）："{mat}" 不在常用材质列表中，请确认是否正确')

        # 5. 备注类别检查
        if remark_col and remark:
            if not any(cat in remark for cat in PART_CATEGORIES):
                errors.append(f'{row_label} · 第{remark_col}列（备注）："{remark}" 未包含零件类别，类别应为：机加工 / 钣金件 / 塑料件 / 外购件')

    passed = len(errors) == 0
    return {"passed": passed, "errors": errors, "warnings": warnings}


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(json.dumps({"passed": False, "errors": ["请提供 Excel 文件路径"], "warnings": []}, ensure_ascii=False))
        sys.exit(1)

    result = check_excel(sys.argv[1])
    print(json.dumps(result, ensure_ascii=False, indent=2))
    sys.exit(0 if result["passed"] else 1)
