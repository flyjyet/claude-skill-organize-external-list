"""验证器 - 文件夹和Excel内容验证"""
import os
from pathlib import Path
import openpyxl
from models.schemas import ValidationResult
from utils.patterns import build_pattern, build_qty_pattern


def _convert_xls_to_xlsx(xls_path: str) -> str:
    """将.xls文件转换为.xlsx格式，返回新文件路径。
    转换成功后将原.xls文件移动到同目录下的 _xls备份 文件夹，
    避免下次提交时因存在两份Excel文件而报错。
    """
    import xlrd
    import shutil
    from openpyxl import Workbook

    xls_path = str(xls_path)
    parent_dir = Path(xls_path).parent
    backup_dir = parent_dir / "_xls备份"

    try:
        wb_xls = xlrd.open_workbook(xls_path, formatting_info=False)
    except xlrd.biffh.XLRDError as e:
        # xlrd无法打开，可能是xlsx文件被命名为.xls，直接复制并改扩展名
        if "xlsx" in str(e).lower() or "not supported" in str(e).lower():
            new_path = xls_path + 'x'  # .xls -> .xlsx
            shutil.copy(xls_path, new_path)
            # 移动原文件到备份文件夹
            backup_dir.mkdir(exist_ok=True)
            shutil.move(xls_path, backup_dir / Path(xls_path).name)
            return new_path
        raise

    sheet_xls = wb_xls.sheet_by_index(0)

    wb_xlsx = Workbook()
    ws_xlsx = wb_xlsx.active

    for row_idx in range(sheet_xls.nrows):
        for col_idx in range(sheet_xls.ncols):
            ws_xlsx.cell(row_idx + 1, col_idx + 1, sheet_xls.cell_value(row_idx, col_idx))

    xlsx_path = xls_path[:-4] + '.xlsx'
    wb_xlsx.save(xlsx_path)

    # 移动原.xls文件到备份文件夹
    backup_dir.mkdir(exist_ok=True)
    shutil.move(xls_path, backup_dir / Path(xls_path).name)

    return xlsx_path


def _load_input_template_headers(template_path: str) -> list:
    """从 input_template.xlsx 读取规定的表头字段列表"""
    from config.manager import get_config_manager
    path = get_config_manager().resolve_path(template_path)
    wb = openpyxl.load_workbook(path)
    return [cell.value for cell in wb.active[1] if cell.value is not None]


def _build_cad_index(folder: str, cad_extensions: set) -> dict:
    """扫描文件夹，建立 stem → {后缀} 的索引（后缀统一小写、去点）"""
    index = {}
    for fname in os.listdir(folder):
        ext = Path(fname).suffix.lower()
        if ext not in cad_extensions:
            continue
        stem = Path(fname).stem
        index.setdefault(stem.lower(), set()).add(ext.lstrip('.'))
    return index


def _resolve_cad_types(required_types: list, aliases: dict) -> dict:
    """将类型名（如 STP）展开为实际后缀集合，返回 {类型名: {后缀,...}}"""
    return {t: set(e.lower() for e in aliases.get(t, [t.lower()])) for t in required_types}


def _check_cad_files(folder: str, parts: list, category: str,
                     business_rules: dict) -> list:
    """检查某类别下所有零件的CAD文件是否齐全。
    CAD文件命名规则：编号 名称+版本.后缀
      - 无版本字段时宽松匹配：名称后紧跟 ASCII 字母（版本号起始）或直接结束
    """
    required_types_cfg = business_rules.get('category_required_cad', {}).get(category, [])
    if not required_types_cfg:
        return []

    aliases = business_rules.get('cad_type_aliases', {
        'STP': ['stp', 'step'], 'PDF': ['pdf'], 'DWG': ['dwg']
    })
    cad_extensions = set(business_rules.get('cad_extensions', []))
    required_map = _resolve_cad_types(required_types_cfg, aliases)
    cad_index = _build_cad_index(folder, cad_extensions)

    errors = []
    for part in parts:
        code = str(part.get('编号') or '').strip()
        name = str(part.get('名称') or '').strip()
        version = str(part.get('版本') or '').strip()
        if not code or not name:
            continue

        expected_stem = f"{code} {name}{version}".lower() if version else f"{code} {name}".lower()
        found_exts = cad_index.get(expected_stem, set())

        if not version and not found_exts:
            prefix = f"{code} {name}".lower()
            for stem, exts in cad_index.items():
                if stem.startswith(prefix):
                    remainder = stem[len(prefix):]
                    if not remainder or (remainder[0].isascii() and remainder[0].isalpha()):
                        found_exts = found_exts | exts

        label = f"零件 {code} {name}"
        for type_name, type_exts in required_map.items():
            if not found_exts & type_exts:
                errors.append(
                    f'{label}: 缺少 {type_name} 文件'
                    + (f'（期望：{expected_stem}.{"/".join(sorted(type_exts))}）' if version else '')
                )
    return errors


def validate_folder(folder_path: str, business_rules: dict) -> ValidationResult:
    """验证文件夹结构：必须含且仅含一个 xlsx/xls，且文件名以有效项目名开头"""
    if not os.path.isdir(folder_path):
        return ValidationResult(False, [f'"{folder_path}" 不是文件夹'])

    excel_files = [f for f in os.listdir(folder_path)
                   if (f.endswith('.xlsx') or f.endswith('.xls')) and not f.startswith('~$')]
    if not excel_files:
        return ValidationResult(False, ["文件夹中没有Excel文件（.xlsx 或 .xls）"])
    if len(excel_files) > 1:
        return ValidationResult(False, [f"文件夹中有 {len(excel_files)} 个Excel文件，只能有1个"])

    excel_name = excel_files[0]
    excel_path = os.path.join(folder_path, excel_name)
    name_no_ext = Path(excel_name).stem

    valid_projects = business_rules.get('valid_projects', [])
    matched_project = next((p for p in valid_projects if name_no_ext.startswith(p)), None)
    if not matched_project:
        return ValidationResult(False, [
            f'Excel文件名 "{excel_name}" 不以有效项目名开头（允许：{", ".join(valid_projects)}）'
        ])

    return ValidationResult(True, excel_path=excel_path, project_name=matched_project)


def validate_excel(filepath: str, check_config: dict, category_map: dict,
                   business_rules: dict, user_config: dict) -> ValidationResult:
    """验证Excel内容。
    field_check_rules 结构：
      {字段: {类别值: {required: bool, blacklist: bool, unique: bool}}}
    每行先判断所属类别，再按该类别对应字段规则检查。
    注意：调用方需确保传入的文件可被openpyxl直接打开（即xlsx格式），
    .xls文件请先通过 _convert_xls_to_xlsx() 转换后再传入。
    """
    errors, warnings = [], []

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
    except Exception as e:
        return ValidationResult(False, [f"无法打开Excel: {e}"])

    user_headers = [cell.value for cell in ws[1]]
    col_map = {name: idx for idx, name in enumerate(user_headers) if name}

    # 规则1：必须包含 input_template 规定的所有字段（可多不能少）
    template_fields = _load_input_template_headers(
        user_config.get('input_template', 'config/input_template.xlsx')
    )
    missing = [f for f in template_fields if f not in col_map]
    if missing:
        return ValidationResult(False, [f'缺少必需列: {", ".join(missing)}'])

    has_version = '版本' in col_map

    # 从新结构 field_check_rules 读取规则
    # 格式：{字段: {类别值: {required, blacklist, unique}}}
    field_check_rules = business_rules.get('field_check_rules', {})

    char_classes = business_rules.get('char_classes', {})
    qty_pattern = build_qty_pattern()
    part_categories = set(category_map.keys())   # 备注关键词集合
    common_materials = set(business_rules.get('common_materials', []))

    # 预构建字符黑名单 pattern：{字段: re.Pattern}（来自用户 check_config）
    patterns = {field: build_pattern(char_classes, set(types))
                for field, types in check_config.items()}

    # 收集每个类别的零件，用于 CAD 检查
    folder = os.path.dirname(os.path.abspath(filepath))
    parts_by_category: dict[str, list] = {v: [] for v in category_map.values()}

    def get_val(row, col_name):
        idx = col_map.get(col_name)
        return str(row[idx]).strip() if idx is not None and row[idx] is not None else ""

    # ── 规则2c unique 检查：按类别分别统计，同类别内不允许重复 ──
    # {字段: {类别值: {值: [行号,...]}}}
    unique_seen: dict[str, dict[str, dict[str, list]]] = {}
    for field, cat_rules in field_check_rules.items():
        for cat_val, rules in cat_rules.items():
            if rules.get('unique'):
                unique_seen.setdefault(field, {}).setdefault(cat_val, {})

    if unique_seen:
        for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if all(v is None or str(v).strip() == "" for v in row):
                continue
            remark = get_val(row, '备注')
            matched_cat_key = next((c for c in part_categories if c in remark), None)
            if not matched_cat_key:
                continue
            cat_val = category_map[matched_cat_key]
            for field, cat_dict in unique_seen.items():
                if cat_val in cat_dict:
                    val = get_val(row, field)
                    if val:
                        cat_dict[cat_val].setdefault(val, []).append(row_num)

        for field, cat_dict in unique_seen.items():
            for cat_val, val_rows in cat_dict.items():
                for val, rows in val_rows.items():
                    if len(rows) > 1:
                        row_list = "、".join(f"第{r}行" for r in rows)
                        errors.append(
                            f'[{cat_val}] {field} 重复值 "{val}"，出现在：{row_list}'
                        )

    # ── 逐行检查 required / blacklist ──
    for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if all(v is None or str(v).strip() == "" for v in row):
            continue

        label = f"第{row_num}行"
        remark = get_val(row, '备注')

        # 先确定该行类别（用于查 field_check_rules）
        matched_cat_key = next((c for c in part_categories if c in remark), None)
        cat_val = category_map[matched_cat_key] if matched_cat_key else None

        # 规则2a required / 规则2b blacklist（按类别查规则）
        for field, cat_rules in field_check_rules.items():
            val = get_val(row, field)
            rules = cat_rules.get(cat_val, {}) if cat_val else {}

            # required 检查
            if rules.get('required') and not val:
                errors.append(f'{label} · {field}: 不能为空')

            # blacklist 检查（仅在字段有值且该类别开启时）
            if rules.get('blacklist') and val and field in patterns:
                if not patterns[field].match(val):
                    errors.append(f'{label} · {field}: "{val}" 包含禁止的字符')

        # 数量格式检查（固定规则，不分类别）
        qty = get_val(row, '数量')
        if qty and not qty_pattern.match(qty):
            errors.append(f'{label} · 数量: "{qty}" 必须为正整数')

        # 材质警告（不在常用列表）
        material = get_val(row, '材质')
        if material and material not in common_materials:
            warnings.append(f'{label} · 材质: "{material}" 不在常用材质列表中')

        # 备注类别检查，同时收集零件信息供 CAD 检查
        if remark:
            if not matched_cat_key:
                errors.append(f'{label} · 备注: "{remark}" 缺少零件类别（{"/".join(part_categories)}）')
            else:
                part_info = {'编号': get_val(row, '编号'), '名称': get_val(row, '名称')}
                if has_version:
                    part_info['版本'] = get_val(row, '版本')
                parts_by_category[cat_val].append(part_info)

    # 规则3：按类别检查CAD文件完整性
    for cat_value, parts in parts_by_category.items():
        if not parts:
            continue
        errors.extend(_check_cad_files(folder, parts, cat_value, business_rules))

    return ValidationResult(not bool(errors), errors, warnings)
