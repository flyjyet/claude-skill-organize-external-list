import sys
import json
import os
import shutil
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from copy import copy
from pathlib import Path

def load_template_headers(template_name, row=1):
    """加载模板表头，row指定表头所在行"""
    script_dir = Path(__file__).parent
    template_path = script_dir.parent / "assets" / template_name
    wb = openpyxl.load_workbook(template_path, data_only=True)
    ws = wb.active
    return [ws.cell(row, col).value for col in range(1, ws.max_column + 1)]

# 输入列名 → 输出列名 的重命名映射（列名不同但含义相同）
COLUMN_RENAME = {'编号': '图号'}

def generate_output(excel_path, quantity):
    """生成格式化的下单资料"""
    try:
        # 读取输出模板表头（第2行）
        output_headers = load_template_headers("output_template_2.xlsx", row=2)

        # 读取输入Excel
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active

        # 获取输入列索引: {列名: 索引}
        headers = [cell.value for cell in ws[1]]
        input_col_map = {name: idx for idx, name in enumerate(headers) if name}

        # 构建 输出列名 → 输入列索引 的映射
        # 1. 同名列直接映射
        # 2. COLUMN_RENAME 中定义的重命名映射
        transfer_map = {}
        reverse_rename = {v: k for k, v in COLUMN_RENAME.items()}
        for out_name in output_headers:
            if not out_name:
                continue
            if out_name in input_col_map:
                transfer_map[out_name] = input_col_map[out_name]
            elif out_name in reverse_rename and reverse_rename[out_name] in input_col_map:
                transfer_map[out_name] = input_col_map[reverse_rename[out_name]]

        remark_idx = input_col_map.get('备注')
        qty_idx = input_col_map.get('数量')

        # 按类别分组，保留所有可映射列的数据
        categories = {'机加工': [], '钣金': [], '塑料件': [], '外购件': []}
        category_map = {'机加工': '机加工', '钣金件': '钣金', '塑料件': '塑料件', '外购件': '外购件'}

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row[remark_idx]:
                continue
            remark = str(row[remark_idx])
            for key, cat in category_map.items():
                if key in remark:
                    item = {}
                    for out_name, in_idx in transfer_map.items():
                        val = row[in_idx]
                        if out_name == '数量' and val is not None:
                            val = int(val) * quantity
                        item[out_name] = val
                    categories[cat].append(item)
                    break

        # 创建输出目录
        input_dir = os.path.dirname(excel_path)
        excel_name = os.path.splitext(os.path.basename(excel_path))[0]
        date_prefix = datetime.now().strftime('%m%d')
        output_base = os.path.join(input_dir, '输出', f'{date_prefix} {excel_name}')
        os.makedirs(output_base, exist_ok=True)

        results = {'categories': {}, 'output_path': output_base}

        # 生成各类别文件
        for category, items in categories.items():
            if not items:
                continue

            if category == '外购件':
                # 外购件直接生成Excel
                excel_file = os.path.join(output_base, f'{date_prefix} {excel_name}——外购件.xlsx')
                create_output_excel(excel_file, items, excel_name)
                results['categories'][category] = {'count': len(items), 'files': [excel_file]}
            else:
                # 其他类别创建子目录
                cat_dir = os.path.join(output_base, f'{date_prefix} {excel_name}——{category}')
                os.makedirs(cat_dir, exist_ok=True)
                excel_file = os.path.join(cat_dir, f'{date_prefix} {excel_name}——{category}.xlsx')
                create_output_excel(excel_file, items, excel_name)

                # 复制关联CAD文件
                cad_files = []
                for item in items:
                    code = item['图号']
                    for ext in ['.DWG', '.dwg', '.PDF', '.pdf', '.STEP', '.step', '.stp', '.STP']:
                        for file in os.listdir(input_dir):
                            if code in file and file.endswith(ext):
                                src = os.path.join(input_dir, file)
                                dst = os.path.join(cat_dir, file)
                                shutil.copy2(src, dst)
                                cad_files.append(file)

                results['categories'][category] = {'count': len(items), 'cad_files': len(cad_files)}

        print(json.dumps({'success': True, 'results': results}, ensure_ascii=False))

    except Exception as e:
        print(json.dumps({'success': False, 'error': str(e)}, ensure_ascii=False))
        sys.exit(1)

def create_output_excel(file_path, items, title):
    """创建输出Excel文件"""
    script_dir = Path(__file__).parent
    template_path = script_dir.parent / 'assets' / 'output_template_2.xlsx'
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    # 读取输出模板表头（第2行），建立 列名→列号 映射
    out_col_map = {}
    for col in range(1, ws.max_column + 1):
        name = ws.cell(2, col).value
        if name:
            out_col_map[name] = col

    # 更新标题
    ws['A1'] = title

    # 写入数据（从第3行开始）
    for idx, item in enumerate(items, 1):
        row_num = idx + 2

        # 序号列自动填充
        if '序号' in out_col_map:
            ws.cell(row_num, out_col_map['序号'], idx)

        # 动态写入所有 item 中的数据
        for col_name, value in item.items():
            if col_name in out_col_map:
                ws.cell(row_num, out_col_map[col_name], value)

        # 复制第3行的格式到新行
        for col in range(1, ws.max_column + 1):
            src_cell = ws.cell(3, col)
            dst_cell = ws.cell(row_num, col)
            dst_cell.font = copy(src_cell.font)
            dst_cell.alignment = copy(src_cell.alignment)
            dst_cell.border = copy(src_cell.border)

    wb.save(file_path)

if __name__ == '__main__':
    if len(sys.argv) != 3:
        print(json.dumps({'success': False, 'error': '参数错误：需要 excel_path 和 quantity'}, ensure_ascii=False))
        sys.exit(1)

    excel_path = sys.argv[1]
    quantity = int(sys.argv[2])
    generate_output(excel_path, quantity)
