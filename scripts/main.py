"""
下单清单整理工具
用法: python main.py [文件夹路径] [套数]
功能: 检查输入 → 验证Excel → 生成分类下单资料
双击运行时自动打开图形界面
"""

import sys
import os
import re
import json
import shutil
import threading
from datetime import datetime
from pathlib import Path
from copy import copy

import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

# ──────────────────── 路径 ────────────────────

ASSETS_DIR  = Path(sys.executable).parent / "assets" if getattr(sys, 'frozen', False) else Path(__file__).parent.parent / "assets"
CONFIG_FILE = ASSETS_DIR.parent / "config.json" if getattr(sys, 'frozen', False) else Path(__file__).parent.parent / "config.json"

DEFAULT_INPUT_TEMPLATE  = ASSETS_DIR / "input_template.xlsx"
DEFAULT_OUTPUT_TEMPLATE = ASSETS_DIR / "output_template.xlsx"

# ──────────────────── 默认配置（所有配置的唯一来源） ────────────────────

DEFAULT_CONFIG = {
    "input_template":  "assets/" + DEFAULT_INPUT_TEMPLATE.name,
    "output_template": "assets/" + DEFAULT_OUTPUT_TEMPLATE.name,
    "category_file":   "assets/categories.json",
    "check_config": {
        "名称": ["中文", "英文", "数字", "空格", "横线", "下划线", "点", "括号", "其他符号"],
        "编号": ["英文", "数字", "横线", "点", "其他符号"],
        "材质": ["英文", "数字", "横线", "空格", "斜杠"],
    }
}

def load_config() -> dict:
    """读取 config.json，缺失字段用默认值补齐"""
    if CONFIG_FILE.exists():
        try:
            with open(CONFIG_FILE, encoding="utf-8") as f:
                data = json.load(f)
            # 补齐缺失的顶层键
            for k, v in DEFAULT_CONFIG.items():
                data.setdefault(k, v)
            return data
        except Exception:
            pass
    return json.loads(json.dumps(DEFAULT_CONFIG))  # deep copy

def save_config(cfg: dict):
    CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

def resolve_tpl(rel_or_abs: str) -> str:
    """assets/xxx → 绝对路径；绝对路径直接返回"""
    p = Path(rel_or_abs)
    return str(p) if p.is_absolute() else str(ASSETS_DIR / p.name)

DEFAULT_CATEGORY_MAP = {
    "机加工": "机加工",
    "钣金件": "钣金",
    "塑料件": "塑料件",
    "外购件": "外购件",
}

def load_category_map(cfg: dict) -> dict:
    """从配置文件加载零件类别映射，失败则用内置默认值"""
    path = resolve_tpl(cfg.get("category_file", DEFAULT_CONFIG["category_file"]))
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and data:
            return data
    except Exception:
        pass
    return dict(DEFAULT_CATEGORY_MAP)

# ──────────────────── 业务常量 ────────────────────

VALID_PROJECTS   = {"TS1000", "TS2000", "V15", "V20"}
COMMON_MATERIALS = {"6061", "SUS304", "POM", "45", "PEEK", "ABS"}
COLUMN_RENAME    = {"编号": "图号"}
CAD_EXTENSIONS   = {'.dwg', '.pdf', '.step', '.stp'}
QTY_PATTERN      = re.compile(r'^\d+$')

CHAR_CLASSES = {
    "中文":    r'\u4e00-\u9fff\u3400-\u4dbf',
    "英文":    r'A-Za-z',
    "数字":    r'0-9',
    "空格":    r' ',
    "横线":    r'\-',
    "下划线":  r'_',
    "斜杠":    r'/',
    "点":      r'\.',
    "括号":    r'\(\)\[\]（）',
    "其他符号": r'\+×\*#@&',
}

# ──────────────────── 工具函数 ────────────────────

def print_header(title):
    print(f"\n{'='*50}\n  {title}\n{'='*50}")

def print_ok(msg):   print(f"  [OK] {msg}")
def print_err(msg):  print(f"  [错误] {msg}")
def print_warn(msg): print(f"  [警告] {msg}")
def print_info(msg): print(f"  {msg}")

def build_pattern(allowed_types: set) -> re.Pattern:
    chars = "".join(CHAR_CLASSES[t] for t in CHAR_CLASSES if t in allowed_types)
    return re.compile(rf'^[{chars}]+$') if chars else re.compile(r'^.*$')

# ──────────────────── 第一步: 文件夹检查 ────────────────────

def check_folder(folder_path):
    if not os.path.isdir(folder_path):
        return None, None, [f'"{folder_path}" 不是文件夹，请以文件夹形式提交']

    xlsx_files = [f for f in os.listdir(folder_path)
                  if f.endswith('.xlsx') and not f.startswith('~$')]
    if len(xlsx_files) == 0:
        return None, None, ["文件夹中没有Excel文件"]
    if len(xlsx_files) > 1:
        return None, None, [f"文件夹中有 {len(xlsx_files)} 个Excel文件，应有且仅有1个"]

    excel_name = os.path.splitext(xlsx_files[0])[0]
    excel_path = os.path.join(folder_path, xlsx_files[0])

    project_name = next((p for p in VALID_PROJECTS if excel_name.startswith(p)), None)
    errors = []
    if project_name is None:
        errors.append(f'文件名 "{excel_name}" 不以合法项目名开头')
        errors.append(f'合法项目名: {", ".join(sorted(VALID_PROJECTS))}')

    return excel_path, project_name, errors

# ──────────────────── 第二步: Excel内容验证 ────────────────────

def check_excel(filepath, check_config=None, category_map=None):
    if check_config is None:
        check_config = {k: set(v) for k, v in DEFAULT_CONFIG["check_config"].items()}
    if category_map is None:
        category_map = dict(DEFAULT_CATEGORY_MAP)
    part_categories = set(category_map.keys())
    errors, warnings = [], []

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        return False, [f"无法读取文件: {e}"], []

    ws = wb.active
    actual_headers = [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]
    num_cols = len(actual_headers)
    col_map  = {actual_headers[i]: i + 1 for i in range(num_cols) if actual_headers[i]}

    required_cols = ["项目号", "名称", "编号", "数量", "材质", "备注"]
    for col_name in required_cols:
        if col_name not in col_map:
            errors.append(f'缺少必需列: "{col_name}"')
    if errors:
        return False, errors, warnings

    remark_col   = col_map.get("备注")
    material_col = col_map.get("材质")
    surface_col  = col_map.get("表面处理")
    code_col     = col_map.get("编号")
    qty_col      = col_map.get("数量")
    name_col     = col_map.get("名称")

    for row in range(2, ws.max_row + 1):
        values = {col: ws.cell(row, col).value for col in range(1, num_cols + 1)}
        # 跳过：全部为空，或仅第1列（项目号）有值、其余全为空
        non_first = [v for col, v in values.items() if col != 1]
        if all(v is None or str(v).strip() == "" for v in non_first):
            continue

        row_label = f"第{row}行"
        remark = str(values[remark_col]).strip() if remark_col and values.get(remark_col) else ""

        # 必填
        for col_name, col_idx in col_map.items():
            if col_idx == 1:
                continue
            if (col_idx == material_col or col_idx == surface_col) and '外购件' in remark:
                continue
            if values.get(col_idx) is None or str(values[col_idx]).strip() == "":
                errors.append(f'{row_label} · {col_name}: 不能为空')

        # 名称
        if name_col and "名称" in check_config:
            val = str(values[name_col]).strip() if values.get(name_col) is not None else ""
            if val and not build_pattern(check_config["名称"]).match(val):
                errors.append(f'{row_label} · 名称: "{val}" 含不允许的字符（允许：{"、".join(check_config["名称"])}）')

        # 编号
        if code_col:
            val = str(values[code_col]).strip() if values[code_col] is not None else ""
            if val and not build_pattern(check_config.get("编号", set())).match(val):
                errors.append(f'{row_label} · 编号: "{val}" 含不允许的字符（允许：{"、".join(check_config.get("编号", []))}）')

        # 数量
        if qty_col:
            val = str(values[qty_col]).strip() if values[qty_col] is not None else ""
            if val and not QTY_PATTERN.match(val):
                errors.append(f'{row_label} · 数量: "{val}" 应为纯整数')

        # 材质
        if material_col:
            val = str(values[material_col]).strip() if values[material_col] is not None else ""
            if val:
                if not build_pattern(check_config.get("材质", set())).match(val):
                    errors.append(f'{row_label} · 材质: "{val}" 含不允许的字符（允许：{"、".join(check_config.get("材质", []))}）')
                else:
                    base = re.split(r'[-\s]', val)[0]
                    if base not in COMMON_MATERIALS:
                        warnings.append(f'{row_label} · 材质: "{val}" 非常用材质')

        # 备注类别
        if remark_col and remark:
            if not any(cat in remark for cat in part_categories):
                errors.append(f'{row_label} · 备注: "{remark}" 缺少零件类别({"/".join(part_categories)})')

    return len(errors) == 0, errors, warnings

# ──────────────────── 第三步: 生成输出 ────────────────────

def load_output_template_headers(tpl=None):
    wb = openpyxl.load_workbook(tpl or resolve_tpl(DEFAULT_CONFIG["output_template"]), data_only=True)
    return [wb.active.cell(2, col).value for col in range(1, wb.active.max_column + 1)]

def build_transfer_map(input_headers, output_headers):
    input_col_map = {name: idx for idx, name in enumerate(input_headers) if name}
    reverse_rename = {v: k for k, v in COLUMN_RENAME.items()}
    transfer_map = {}
    for out_name in output_headers:
        if not out_name:
            continue
        if out_name in input_col_map:
            transfer_map[out_name] = input_col_map[out_name]
        elif out_name in reverse_rename and reverse_rename[out_name] in input_col_map:
            transfer_map[out_name] = input_col_map[reverse_rename[out_name]]
    return transfer_map

def create_output_excel(file_path, items, title, tpl):
    wb = openpyxl.load_workbook(tpl)
    ws = wb.active
    out_col_map = {ws.cell(2, col).value: col for col in range(1, ws.max_column + 1)
                   if ws.cell(2, col).value}
    ws['A1'] = title
    for idx, item in enumerate(items, 1):
        r = idx + 2
        if '序号' in out_col_map:
            ws.cell(r, out_col_map['序号'], idx)
        for col_name, value in item.items():
            if col_name in out_col_map:
                ws.cell(r, out_col_map[col_name], value)
        for col in range(1, ws.max_column + 1):
            src, dst = ws.cell(3, col), ws.cell(r, col)
            dst.font      = copy(src.font)
            dst.alignment = copy(src.alignment)
            dst.border    = copy(src.border)
    wb.save(file_path)

def generate_output(excel_path, quantity, output_tpl, category_map=None):
    if category_map is None:
        category_map = dict(DEFAULT_CATEGORY_MAP)
    output_headers = load_output_template_headers(output_tpl)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    input_headers = [cell.value for cell in ws[1]]
    transfer_map  = build_transfer_map(input_headers, output_headers)
    input_col_map = {name: idx for idx, name in enumerate(input_headers) if name}
    remark_idx    = input_col_map.get('备注')

    # 备注列不写入输出（仅用于分类）
    transfer_map.pop('备注', None)

    categories = {cat: [] for cat in category_map.values()}
    for row in ws.iter_rows(min_row=2, values_only=True):
        # 跳过：除第1列（项目号）外其余全为空的行
        if all(v is None or str(v).strip() == "" for v in row[1:]):
            continue
        remark = str(row[remark_idx]) if remark_idx is not None and row[remark_idx] else ""
        for key, cat in category_map.items():
            if key in remark:
                item = {out: (int(row[in_]) * quantity if out == '数量' and row[in_] is not None else row[in_])
                        for out, in_ in transfer_map.items()}
                categories[cat].append(item)
                break

    input_dir   = os.path.dirname(os.path.abspath(excel_path))
    excel_name  = os.path.splitext(os.path.basename(excel_path))[0]
    date_prefix = datetime.now().strftime('%m%d')
    output_base = os.path.join(input_dir, '输出', f'{date_prefix} {excel_name}')
    os.makedirs(output_base, exist_ok=True)

    results = {}
    for category, items in categories.items():
        if not items:
            continue
        if category == '外购件':
            create_output_excel(os.path.join(output_base, f'{date_prefix} {excel_name}——外购件.xlsx'),
                                items, excel_name, output_tpl)
            results[category] = {'count': len(items), 'cad_files': 0}
        else:
            cat_dir = os.path.join(output_base, f'{date_prefix} {excel_name}——{category}')
            os.makedirs(cat_dir, exist_ok=True)
            create_output_excel(os.path.join(cat_dir, f'{date_prefix} {excel_name}——{category}.xlsx'),
                                items, excel_name, output_tpl)
            cad_count = 0
            for item in items:
                code = str(item.get('图号', ''))
                if not code:
                    continue
                for file in os.listdir(input_dir):
                    if code in file and os.path.splitext(file)[1].lower() in CAD_EXTENSIONS:
                        shutil.copy2(os.path.join(input_dir, file), os.path.join(cat_dir, file))
                        cad_count += 1
            results[category] = {'count': len(items), 'cad_files': cad_count}

    return output_base, results

# ──────────────────── CLI 主流程 ────────────────────

def run_cli(folder_path, quantity=None):
    cfg = load_config()
    print_header("第一步: 文件夹检查")
    excel_path, project_name, folder_errors = check_folder(folder_path)
    if folder_errors:
        for e in folder_errors: print_err(e)
        sys.exit(1)
    print_ok(f"项目: {project_name}")
    print_ok(f"Excel: {os.path.basename(excel_path)}")

    print_header("第二步: Excel内容验证")
    check_config = {k: set(v) for k, v in cfg["check_config"].items()}
    category_map = load_category_map(cfg)
    passed, errors, warnings = check_excel(excel_path, check_config, category_map)
    for w in warnings: print_warn(w)
    if not passed:
        for e in errors: print_err(e)
        sys.exit(1)
    print_ok("内容验证通过")

    if quantity is None:
        try:
            quantity = int(input("\n  请输入下单套数: "))
        except (ValueError, EOFError):
            print_err("套数必须为整数"); sys.exit(1)
    if quantity <= 0:
        print_err("套数必须大于0"); sys.exit(1)

    print_header(f"第三步: 生成下单资料 (×{quantity}套)")
    output_tpl = resolve_tpl(cfg["output_template"])
    output_path, results = generate_output(excel_path, quantity, output_tpl, category_map)

    print_header("完成")
    print_info(f"输出目录: {output_path}")
    total_parts = total_cad = 0
    for cat in ['机加工', '钣金', '塑料件', '外购件']:
        if cat in results:
            c, cad = results[cat]['count'], results[cat]['cad_files']
            total_parts += c; total_cad += cad
            print_info(f"  {cat}: {c} 个零件{f', CAD {cad}个' if cad else ''}")
    print_info(f"合计: {total_parts} 个零件, {total_cad} 个CAD文件")

# ──────────────────── GUI ────────────────────

def run_gui(init_folder=None, init_qty=None):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    # ── 全局配置状态（主窗口和设置窗口共享） ──
    cfg = load_config()

    root = tk.Tk()
    root.title("下单清单整理工具")
    root.resizable(False, False)

    folder_var = tk.StringVar(value=init_folder or "")
    qty_var    = tk.StringVar(value=str(init_qty) if init_qty else "1")

    # ════════════════════════════════════════
    #  设置窗口
    # ════════════════════════════════════════
    def open_settings():
        nonlocal cfg
        win = tk.Toplevel(root)
        win.title("设置")
        win.resizable(False, False)
        win.grab_set()  # 模态

        nb = ttk.Notebook(win)
        nb.pack(fill="both", expand=True, padx=12, pady=(12, 4))

        pad = dict(padx=10, pady=5)

        # ── Tab 1: 模板路径 ──────────────────
        tab_tpl = tk.Frame(nb)
        nb.add(tab_tpl, text="  模板路径  ")

        in_tpl_var  = tk.StringVar(value=cfg["input_template"])
        out_tpl_var = tk.StringVar(value=cfg["output_template"])

        def pick_tpl(var):
            path = filedialog.askopenfilename(
                parent=win, filetypes=[("Excel文件", "*.xlsx")],
                initialdir=str(ASSETS_DIR))
            if path:
                p = Path(path)
                try:
                    var.set("assets/" + p.relative_to(ASSETS_DIR).name)
                except ValueError:
                    var.set(path)

        for row_i, (label, var) in enumerate([("输入模板：", in_tpl_var), ("输出模板：", out_tpl_var)]):
            tk.Label(tab_tpl, text=label, font=("微软雅黑", 10)).grid(
                row=row_i, column=0, sticky="e", **pad)
            tk.Entry(tab_tpl, textvariable=var, width=36, font=("微软雅黑", 10)).grid(
                row=row_i, column=1, **pad)
            tk.Button(tab_tpl, text="浏览…", font=("微软雅黑", 10),
                      command=lambda v=var: pick_tpl(v)).grid(
                row=row_i, column=2, padx=(0, 10))

        tk.Label(tab_tpl, text="提示：assets/ 开头的路径相对于程序根目录",
                 font=("微软雅黑", 8), fg="#888").grid(
            row=2, column=0, columnspan=3, pady=(0, 8))

        # ── Tab 2: 字段校验 ──────────────────
        tab_chk = tk.Frame(nb)
        nb.add(tab_chk, text="  字段校验  ")

        fields = ["名称", "编号", "材质"]
        chk_vars = {}  # {field: {char_type: BooleanVar}}

        # 表头
        for col_i, field in enumerate(fields):
            tk.Label(tab_chk, text=field, font=("微软雅黑", 10, "bold"),
                     width=10, anchor="center").grid(row=0, column=col_i + 1, pady=(8, 2))

        # 复选框
        for row_i, char_type in enumerate(CHAR_CLASSES.keys(), 1):
            tk.Label(tab_chk, text=char_type, font=("微软雅黑", 9),
                     anchor="e", width=8).grid(row=row_i, column=0, sticky="e", padx=(10, 4))
            for col_i, field in enumerate(fields):
                chk_vars.setdefault(field, {})
                default_on = char_type in cfg["check_config"].get(field, [])
                var = tk.BooleanVar(value=default_on)
                chk_vars[field][char_type] = var
                tk.Checkbutton(tab_chk, variable=var).grid(
                    row=row_i, column=col_i + 1, padx=10)

        # ── Tab 3: 零件类别 ──────────────────────
        tab_cat = tk.Frame(nb)
        nb.add(tab_cat, text="  零件类别  ")

        cat_file_var = tk.StringVar(value=cfg.get("category_file", DEFAULT_CONFIG["category_file"]))

        tk.Label(tab_cat, text="类别配置文件：", font=("微软雅黑", 10)).grid(
            row=0, column=0, sticky="e", padx=10, pady=8)
        tk.Entry(tab_cat, textvariable=cat_file_var, width=36, font=("微软雅黑", 10)).grid(
            row=0, column=1, padx=4, pady=8)

        def pick_cat_file():
            path = filedialog.askopenfilename(
                parent=win, filetypes=[("JSON文件", "*.json")],
                initialdir=str(ASSETS_DIR))
            if path:
                p = Path(path)
                try:
                    cat_file_var.set("assets/" + p.relative_to(ASSETS_DIR).name)
                except ValueError:
                    cat_file_var.set(path)

        tk.Button(tab_cat, text="浏览…", font=("微软雅黑", 10),
                  command=pick_cat_file).grid(row=0, column=2, padx=(0, 10))

        # 实时预览当前类别文件内容
        tk.Label(tab_cat, text="当前类别（输入→输出目录名）：",
                 font=("微软雅黑", 9), fg="#555").grid(
            row=1, column=0, columnspan=3, sticky="w", padx=10)

        preview_text = tk.Text(tab_cat, width=46, height=10, font=("Consolas", 9),
                               bg="#f5f5f5", relief="sunken")
        preview_text.grid(row=2, column=0, columnspan=3, padx=10, pady=(2, 4))

        def refresh_preview(*_):
            preview_text.config(state="normal")
            preview_text.delete("1.0", "end")
            path = resolve_tpl(cat_file_var.get().strip())
            try:
                with open(path, encoding="utf-8") as f:
                    data = json.load(f)
                for k, v in data.items():
                    preview_text.insert("end", f"  {k}  →  {v}\n")
            except FileNotFoundError:
                preview_text.insert("end", f"（文件不存在：{path}）\n", )
            except Exception as e:
                preview_text.insert("end", f"（读取失败：{e}）\n")
            preview_text.config(state="disabled")

        cat_file_var.trace_add("write", refresh_preview)
        refresh_preview()  # 初始刷新

        tk.Label(tab_cat,
                 text="提示：直接编辑 JSON 文件可增删类别，格式：{\"输入备注关键字\": \"输出目录名\"}",
                 font=("微软雅黑", 8), fg="#888", wraplength=340, justify="left").grid(
            row=3, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 8))

        # ── 底部按钮 ─────────────────────────
        btn_bar = tk.Frame(win)
        btn_bar.pack(fill="x", padx=12, pady=8)

        def do_save():
            nonlocal cfg
            new_cfg = {
                "input_template":  in_tpl_var.get().strip(),
                "output_template": out_tpl_var.get().strip(),
                "category_file":   cat_file_var.get().strip(),
                "check_config": {
                    field: [ct for ct, v in types.items() if v.get()]
                    for field, types in chk_vars.items()
                }
            }
            save_config(new_cfg)
            cfg = new_cfg
            messagebox.showinfo("保存成功", "配置已保存。", parent=win)
            win.destroy()

        def do_reset():
            if not messagebox.askyesno("恢复默认", "确定要将所有配置恢复为默认值吗？", parent=win):
                return
            in_tpl_var.set(DEFAULT_CONFIG["input_template"])
            out_tpl_var.set(DEFAULT_CONFIG["output_template"])
            cat_file_var.set(DEFAULT_CONFIG["category_file"])
            for field, types in chk_vars.items():
                for ct, var in types.items():
                    var.set(ct in DEFAULT_CONFIG["check_config"].get(field, []))

        tk.Button(btn_bar, text="  保存  ", font=("微软雅黑", 10, "bold"),
                  bg="#2d7be5", fg="white", command=do_save).pack(side="right", padx=4)
        tk.Button(btn_bar, text="恢复默认", font=("微软雅黑", 10),
                  command=do_reset).pack(side="right", padx=4)
        tk.Button(btn_bar, text="取消", font=("微软雅黑", 10),
                  command=win.destroy).pack(side="right", padx=4)

    # ════════════════════════════════════════
    #  主窗口布局
    # ════════════════════════════════════════
    pad = dict(padx=12, pady=6)

    # 标题行 + 设置按钮
    title_bar = tk.Frame(root)
    title_bar.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(14, 4))
    tk.Label(title_bar, text="下单清单整理工具",
             font=("微软雅黑", 14, "bold")).pack(side="left", padx=16)
    tk.Button(title_bar, text="⚙ 设置", font=("微软雅黑", 10),
              command=open_settings).pack(side="right", padx=12)

    # 文件夹
    tk.Label(root, text="下单文件夹：", font=("微软雅黑", 10)).grid(
        row=1, column=0, sticky="e", **pad)
    tk.Entry(root, textvariable=folder_var, width=44,
             font=("微软雅黑", 10)).grid(row=1, column=1, **pad)
    tk.Button(root, text="浏览…", font=("微软雅黑", 10),
              command=lambda: folder_var.set(
                  filedialog.askdirectory() or folder_var.get())
              ).grid(row=1, column=2, padx=(0, 12))

    # 套数
    tk.Label(root, text="下单套数：", font=("微软雅黑", 10)).grid(
        row=2, column=0, sticky="e", **pad)
    tk.Spinbox(root, from_=1, to=9999, textvariable=qty_var,
               width=8, font=("微软雅黑", 10)).grid(
        row=2, column=1, sticky="w", **pad)

    ttk.Separator(root, orient="horizontal").grid(
        row=3, column=0, columnspan=3, sticky="ew", padx=12, pady=4)

    # 日志
    tk.Label(root, text="运行日志：", font=("微软雅黑", 10)).grid(
        row=4, column=0, sticky="ne", **pad)
    log_frame = tk.Frame(root)
    log_frame.grid(row=4, column=1, columnspan=2, **pad)
    log_text = tk.Text(log_frame, width=52, height=14, font=("Consolas", 9),
                       state="disabled", bg="#f5f5f5", relief="sunken")
    scroll = tk.Scrollbar(log_frame, command=log_text.yview)
    log_text.config(yscrollcommand=scroll.set)
    log_text.pack(side="left")
    scroll.pack(side="right", fill="y")

    # 进度条
    progress = ttk.Progressbar(root, mode="indeterminate", length=420)
    progress.grid(row=5, column=0, columnspan=3, padx=12, pady=(0, 4))

    # 按钮
    btn_frame = tk.Frame(root)
    btn_frame.grid(row=6, column=0, columnspan=3, pady=(4, 16))
    run_btn  = tk.Button(btn_frame, text="  开始生成  ",
                         font=("微软雅黑", 11, "bold"), bg="#2d7be5", fg="white")
    open_btn = tk.Button(btn_frame, text="打开输出目录",
                         font=("微软雅黑", 10), state="disabled")
    run_btn.pack(side="left", padx=8)
    open_btn.pack(side="left", padx=8)

    output_path_holder = [None]

    # ── 日志工具 ──
    def log(msg, tag=""):
        log_text.config(state="normal")
        log_text.insert("end", msg + "\n", tag)
        log_text.see("end")
        log_text.config(state="disabled")

    log_text.tag_config("ok",   foreground="#1a7d1a")
    log_text.tag_config("err",  foreground="#cc0000")
    log_text.tag_config("warn", foreground="#b87800")
    log_text.tag_config("head", foreground="#1a1aff", font=("Consolas", 9, "bold"))

    def clear_log():
        log_text.config(state="normal")
        log_text.delete("1.0", "end")
        log_text.config(state="disabled")

    # ── 开始生成 ──
    def do_run():
        folder  = folder_var.get().strip()
        qty_str = qty_var.get().strip()

        if not folder:
            messagebox.showwarning("提示", "请先选择下单文件夹")
            return
        try:
            qty = int(qty_str)
            assert qty > 0
        except Exception:
            messagebox.showerror("错误", "套数必须为正整数")
            return

        current_cfg = load_config()  # 读最新配置
        in_tpl  = resolve_tpl(current_cfg["input_template"])
        out_tpl = resolve_tpl(current_cfg["output_template"])

        if not os.path.isfile(in_tpl):
            messagebox.showerror("错误", f"输入模板不存在：\n{in_tpl}\n\n请在设置中修改路径。")
            return
        if not os.path.isfile(out_tpl):
            messagebox.showerror("错误", f"输出模板不存在：\n{out_tpl}\n\n请在设置中修改路径。")
            return

        check_config = {k: set(v) for k, v in current_cfg["check_config"].items()}
        category_map = load_category_map(current_cfg)
        run_btn.config(state="disabled")
        open_btn.config(state="disabled")
        output_path_holder[0] = None
        clear_log()
        progress.start(10)

        def worker():
            try:
                log("══ 第一步: 文件夹检查 ══", "head")
                excel_path, project_name, folder_errors = check_folder(folder)
                if folder_errors:
                    for e in folder_errors: log(f"[错误] {e}", "err")
                    return
                log(f"[OK] 项目: {project_name}", "ok")
                log(f"[OK] Excel: {os.path.basename(excel_path)}", "ok")
                other = [f for f in os.listdir(folder)
                         if not f.endswith('.xlsx') and not f.startswith('~$')
                         and os.path.isfile(os.path.join(folder, f))]
                if other:
                    log(f"  附件: {len(other)} 个 ({', '.join(f.split('.')[-1].upper() for f in other[:5])}...)")

                log("══ 第二步: Excel内容验证 ══", "head")
                passed, errors, warnings = check_excel(excel_path, check_config, category_map)
                for w in warnings: log(f"[警告] {w}", "warn")
                if not passed:
                    for e in errors: log(f"[错误] {e}", "err")
                    log("验证失败，请修改后重新运行。", "err")
                    return
                log("[OK] 内容验证通过", "ok")

                log(f"══ 第三步: 生成下单资料 (×{qty}套) ══", "head")
                out_path, results = generate_output(excel_path, qty, out_tpl, category_map)
                output_path_holder[0] = out_path

                log("══ 完成 ══", "head")
                log(f"  输出目录: {out_path}")
                total_parts = total_cad = 0
                for cat in ['机加工', '钣金', '塑料件', '外购件']:
                    if cat in results:
                        c, cad = results[cat]['count'], results[cat]['cad_files']
                        total_parts += c; total_cad += cad
                        log(f"  {cat}: {c} 个零件{'，CAD ' + str(cad) + ' 个' if cad else ''}", "ok")
                log(f"  合计: {total_parts} 个零件，{total_cad} 个CAD文件", "ok")
                root.after(0, lambda: open_btn.config(state="normal"))

            except Exception as ex:
                log(f"[错误] 意外错误: {ex}", "err")
            finally:
                root.after(0, lambda: (progress.stop(), run_btn.config(state="normal")))

        threading.Thread(target=worker, daemon=True).start()

    run_btn.config(command=do_run)
    open_btn.config(command=lambda: os.startfile(output_path_holder[0]) if output_path_holder[0] else None)

    root.mainloop()

# ──────────────────── 入口 ────────────────────

def main():
    if len(sys.argv) >= 2:
        run_cli(sys.argv[1], int(sys.argv[2]) if len(sys.argv) >= 3 else None)
    else:
        run_gui()

if __name__ == '__main__':
    main()

