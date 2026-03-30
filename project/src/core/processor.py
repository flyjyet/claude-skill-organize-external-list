"""数据处理器 - Excel数据处理和输出生成"""
import os
import shutil
from datetime import datetime
from pathlib import Path
from copy import copy
import openpyxl
from models.schemas import ProcessResult, CategoryResult
from .file_handler import copy_cad_files


def process_excel_data(excel_path: str, quantity: int, config: dict) -> ProcessResult:
    """处理Excel数据并生成输出"""
    input_dir = os.path.dirname(os.path.abspath(excel_path))
    # excel_name = 项目名+改进原因，如 "TS2000夹爪材质改进"
    excel_name = os.path.splitext(os.path.basename(excel_path))[0]

    business_rules = config['business']
    category_map = config['categories']
    user_config = config['user']

    naming = business_rules.get('output_naming', {})
    date_str = datetime.now().strftime(naming.get('date_format', '%m%d'))
    date_name_sep = naming.get('date_name_sep', ' ')          # 日期与项目名之间，默认空格
    reason_category_sep = naming.get('reason_category_sep', '——')  # 项目名与类别之间，默认——
    output_folder = naming.get('output_folder', '输出')

    # 规则5：下单资料文件夹 = 日期 + date_name_sep + excel_name
    order_folder_name = f'{date_str}{date_name_sep}{excel_name}'
    output_base = os.path.join(input_dir, output_folder, order_folder_name)
    os.makedirs(output_base, exist_ok=True)

    # 读取并分类数据
    categories_data = _categorize_parts(excel_path, quantity, category_map, business_rules, user_config)

    results = {}
    cad_extensions = set(business_rules.get('cad_extensions', []))

    for category, items in categories_data.items():
        if not items:
            continue

        # 规则4&5：类别文件夹名 = Excel文件名 = 日期+sep+excel_name+reason_category_sep+类别
        category_entry_name = f'{order_folder_name}{reason_category_sep}{category}'
        category_dir = os.path.join(output_base, category_entry_name)
        os.makedirs(category_dir, exist_ok=True)

        # 规则4：Excel文件名与类别文件夹名严格一致
        output_file = os.path.join(category_dir, f'{category_entry_name}.xlsx')
        _create_output_excel(output_file, items, user_config['output_template'], excel_name)

        # 规则6：复制CAD文件到对应类别文件夹
        part_codes = [item.get('图号', '') for item in items]
        cad_count = copy_cad_files(input_dir, category_dir, part_codes, cad_extensions)

        results[category] = CategoryResult(count=len(items), cad_files=cad_count)

    return ProcessResult(output_path=output_base, categories=results)


def _categorize_parts(excel_path: str, quantity: int, category_map: dict,
                      business_rules: dict, user_config: dict) -> dict:
    """按类别分类零件"""
    # 尝试打开，如果失败且是.xls文件则转换
    try:
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
    except Exception as e:
        if 'does not support' in str(e) and '.xls' in excel_path.lower():
            from .validator import _convert_xls_to_xlsx
            excel_path = _convert_xls_to_xlsx(excel_path)
            wb = openpyxl.load_workbook(excel_path)
            ws = wb.active
        else:
            raise

    input_headers = [cell.value for cell in ws[1]]
    output_headers = _load_output_headers(user_config['output_template'])
    transfer_map = _build_transfer_map(input_headers, output_headers, business_rules)

    input_col_map = {name: idx for idx, name in enumerate(input_headers) if name}
    remark_idx = input_col_map.get('备注')

    # 备注列不写入输出
    transfer_map.pop('备注', None)

    categories = {cat: [] for cat in category_map.values()}

    for row in ws.iter_rows(min_row=2, values_only=True):
        if all(v is None or str(v).strip() == "" for v in row):
            continue

        remark = str(row[remark_idx]) if remark_idx is not None and row[remark_idx] else ""

        for key, cat in category_map.items():
            if key in remark:
                item = {}
                for out_col, in_idx in transfer_map.items():
                    val = row[in_idx]
                    if out_col == '数量' and val is not None:
                        item[out_col] = int(val) * quantity
                    else:
                        # 清理数据：删除换行符和前后空格
                        if isinstance(val, str):
                            val = val.replace('\n', '').replace('\r', '').strip()
                        item[out_col] = val
                categories[cat].append(item)
                break

    return categories


def _load_output_headers(template_path: str) -> list:
    """加载输出模板第2行表头"""
    from config.manager import get_config_manager
    path = get_config_manager().resolve_path(template_path)
    wb = openpyxl.load_workbook(path)
    return [cell.value for cell in wb.active[2]]


def _build_transfer_map(input_headers: list, output_headers: list, business_rules: dict) -> dict:
    """构建输入→输出列映射（支持列重命名配置）"""
    column_rename = business_rules.get('column_rename', {})
    transfer_map = {}
    for out_col in output_headers:
        if out_col is None:
            continue
        # 查找输入列名：可能经过 column_rename 映射
        in_col = next((k for k, v in column_rename.items() if v == out_col), out_col)
        if in_col in input_headers:
            transfer_map[out_col] = input_headers.index(in_col)
    return transfer_map


def _create_output_excel(file_path: str, items: list, template_path: str, excel_name: str):
    """创建输出Excel：
    - 直接复制模板文件（保留所有格式：合并单元格、列宽、行高、边框、填充）
    - 第1行标题替换为 excel_name（即项目名+改进原因）
    - 序号列自动填充 1,2,3...
    - 数据行格式从模板第3行复制
    """
    from config.manager import get_config_manager
    tpl_path = get_config_manager().resolve_path(template_path)

    # 直接复制模板，保留全部格式
    shutil.copy2(tpl_path, file_path)

    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    # 规则4：第1行标题改为用户 Excel 文件名
    ws['A1'] = excel_name

    # 第2行表头（含 None 占位）
    headers = [cell.value for cell in ws[2]]

    # 清除模板示例数据（第3行起）
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        for cell in row:
            cell.value = None

    # 从模板加载数据行格式参考（第3行）
    tpl_wb = openpyxl.load_workbook(tpl_path)
    tpl_data_row = list(tpl_wb.active[3])

    # 写入数据，复制模板数据行格式
    for row_idx, item in enumerate(items, start=3):
        for col_idx, header in enumerate(headers, 1):
            out_cell = ws.cell(row_idx, col_idx)
            if col_idx <= len(tpl_data_row):
                tpl_cell = tpl_data_row[col_idx - 1]
                out_cell.font = copy(tpl_cell.font)
                out_cell.alignment = copy(tpl_cell.alignment)
                out_cell.border = copy(tpl_cell.border)
                out_cell.fill = copy(tpl_cell.fill)
            if header == '序号':
                out_cell.value = row_idx - 2
            elif header:
                out_cell.value = item.get(header)

    wb.save(file_path)
