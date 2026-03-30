"""设置窗口"""
import json
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import messagebox
from .components import create_file_picker


_CAD_TYPES = ["PDF", "STP", "DWG"]


def _make_tag_list_widget(parent, theme, initial_items: list, row: int, label: str):
    """可增删的标签列表控件，返回 (frame, get_fn)"""
    ttk.Label(parent, text=label, font=theme.get_font('normal')).grid(
        row=row, column=0, sticky=NE, padx=10, pady=(10, 2))
    frame = ttk.Frame(parent, relief="groove", borderwidth=1)
    frame.grid(row=row, column=1, columnspan=2, sticky=EW, padx=10, pady=(10, 2))
    items = list(initial_items)
    chip_frame = ttk.Frame(frame)
    chip_frame.pack(fill=X, padx=6, pady=4)

    def rebuild():
        for w in chip_frame.winfo_children():
            w.destroy()
        for i, val in enumerate(items):
            chip = ttk.Frame(chip_frame)
            chip.pack(side=LEFT, padx=2, pady=2)
            ttk.Label(chip, text=val, font=theme.get_font('small'),
                      bootstyle="inverse-secondary", padding=(4, 1)).pack(side=LEFT)
            ttk.Button(chip, text="×", width=2, bootstyle="link-danger",
                       command=lambda idx=i: remove(idx)).pack(side=LEFT)

    def remove(idx):
        items.pop(idx)
        rebuild()

    add_frame = ttk.Frame(frame)
    add_frame.pack(fill=X, padx=6, pady=(0, 4))
    entry_var = ttk.StringVar()
    entry = ttk.Entry(add_frame, textvariable=entry_var, width=14, font=theme.get_font('small'))
    entry.pack(side=LEFT, padx=(0, 4))

    def add_item():
        val = entry_var.get().strip()
        if val and val not in items:
            items.append(val)
            entry_var.set("")
            rebuild()

    entry.bind("<Return>", lambda _: add_item())
    ttk.Button(add_frame, text="＋ 添加", command=add_item,
               bootstyle="secondary-outline").pack(side=LEFT)
    rebuild()
    return frame, lambda: list(items)


def open_settings_window(parent, config_mgr, theme):
    """打开设置窗口"""
    win = ttk.Toplevel(parent)
    win.title("设置")
    win.geometry("760x850")
    win.resizable(True, True)

    cfg = config_mgr.get_user_config()
    business = config_mgr.get_business_rules()
    categories = config_mgr.get_category_map()  # {备注关键词: 类别值}

    nb = ttk.Notebook(win)
    nb.pack(fill=BOTH, expand=True, padx=10, pady=(10, 0))

    # ── 公共数据准备 ──────────────────────────────
    field_check_rules = business.get('field_check_rules', {})
    import openpyxl as _opxl
    _tpl_path = config_mgr.resolve_path(cfg.get('input_template', 'config/input_template.xlsx'))
    try:
        _tpl_wb = _opxl.load_workbook(_tpl_path)
        template_fields = [c.value for c in _tpl_wb.active[1] if c.value]
    except Exception:
        template_fields = list(field_check_rules.keys()) or ["名称", "编号", "数量", "材质", "备注"]
    cat_values = list(dict.fromkeys(categories.values()))

    # matrix_vars[字段][类别值] = {required, blacklist, unique: BooleanVar}
    matrix_vars: dict = {}
    for field in template_fields:
        matrix_vars[field] = {}
        for cat_val in cat_values:
            saved = field_check_rules.get(field, {}).get(cat_val, {})
            matrix_vars[field][cat_val] = {
                'required':  ttk.BooleanVar(value=bool(saved.get('required',  False))),
                'blacklist': ttk.BooleanVar(value=bool(saved.get('blacklist', False))),
                'unique':    ttk.BooleanVar(value=bool(saved.get('unique',    False))),
            }

    def _make_check_matrix(parent_frame, check_key: str, hint: str, style: str):
        """渲染字段(行) × 类别(列)的勾选矩阵"""
        ttk.Label(parent_frame, text=hint, font=theme.get_font('small'),
                  foreground="gray").grid(
            row=0, column=0, columnspan=len(cat_values)+1,
            sticky=W, padx=14, pady=(10, 6))
        # 表头：类别名
        for col_i, cat_val in enumerate(cat_values):
            ttk.Label(parent_frame, text=cat_val, font=theme.get_font('heading'),
                      anchor=CENTER, width=10).grid(
                row=1, column=col_i+1, padx=10, pady=4)
        # 行：字段名 + Toggle
        for row_i, field in enumerate(template_fields, start=2):
            ttk.Label(parent_frame, text=field, font=theme.get_font('normal'),
                      anchor=E, width=8).grid(
                row=row_i, column=0, padx=(14, 8), pady=8, sticky=E)
            for col_i, cat_val in enumerate(cat_values):
                var = matrix_vars[field][cat_val][check_key]
                ttk.Checkbutton(parent_frame, variable=var,
                                bootstyle=style).grid(
                    row=row_i, column=col_i+1, padx=10, pady=6)

    # ──────────────────────────────────────────────
    # Tab 1: 字段校验（三个子Tab，每个只做一件事）
    # ──────────────────────────────────────────────
    tab_chk = ttk.Frame(nb)
    nb.add(tab_chk, text="  字段校验  ")

    sub_nb = ttk.Notebook(tab_chk)
    sub_nb.pack(fill=BOTH, expand=True, padx=4, pady=4)

    # ① 必填检查
    sub_req = ttk.Frame(sub_nb)
    sub_nb.add(sub_req, text="  ① 必填  ")
    _make_check_matrix(sub_req, 'required',
                       "勾选 = 该字段在对应类别下不允许为空（例：外购件的材质可不填）",
                       "success-round-toggle")

    # ② 唯一性检查
    sub_unq = ttk.Frame(sub_nb)
    sub_nb.add(sub_unq, text="  ② 不允许重复  ")
    _make_check_matrix(sub_unq, 'unique',
                       "勾选 = 该字段在对应类别下不允许出现重复值（不同类别之间互不影响）",
                       "warning-round-toggle")

    # ③ 字符黑名单
    sub_blk = ttk.Frame(sub_nb)
    sub_nb.add(sub_blk, text="  ③ 字符检查  ")
    _make_check_matrix(sub_blk, 'blacklist',
                       "勾选 = 对该字段/类别启用字符黑名单（具体禁止哪些字符见下方配置）",
                       "primary-round-toggle")

    char_classes = business.get('char_classes', {})
    chk_vars: dict = {}
    blacklist_fields = [f for f in template_fields if f not in ("项目号", "数量")]
    n_fields = len(template_fields)

    ttk.Separator(sub_blk, orient=HORIZONTAL).grid(
        row=n_fields+3, column=0, columnspan=len(cat_values)+1,
        sticky=EW, padx=10, pady=(12, 6))
    ttk.Label(sub_blk, text="禁止的字符类型（对上方勾选的字段/类别生效，按字段独立配置）",
              font=theme.get_font('small'), foreground="gray").grid(
        row=n_fields+4, column=0, columnspan=len(cat_values)+1,
        sticky=W, padx=14, pady=(0, 4))

    for col_i, field in enumerate(blacklist_fields):
        ttk.Label(sub_blk, text=f"{field}：", font=theme.get_font('small')).grid(
            row=n_fields+5, column=col_i, sticky=W, padx=10, pady=2)
        chk_vars[field] = {}
        for r_i, char_type in enumerate(char_classes.keys(), n_fields+6):
            default_on = char_type in cfg.get('check_config', {}).get(field, [])
            var = ttk.BooleanVar(value=default_on)
            chk_vars[field][char_type] = var
            ttk.Checkbutton(sub_blk, text=char_type, variable=var,
                            bootstyle="round-toggle").grid(
                row=r_i, column=col_i, sticky=W, padx=10)

    # 其他符号编辑框
    other_symbols_row = n_fields + 6 + len(char_classes)
    ttk.Label(sub_blk, text="其他符号内容：", font=theme.get_font('small')).grid(
        row=other_symbols_row, column=0, sticky=W, padx=10, pady=(10, 2))
    other_symbols_var = ttk.StringVar(value=char_classes.get('其他符号', ''))
    ttk.Entry(sub_blk, textvariable=other_symbols_var, width=30,
              font=theme.get_font('small')).grid(
        row=other_symbols_row+1, column=0, columnspan=len(blacklist_fields),
        sticky=W, padx=10, pady=2)
    ttk.Label(sub_blk, text="示例：\\+×\\*#@& （正则表达式格式，特殊字符需转义）",
              font=theme.get_font('small'), foreground="gray").grid(
        row=other_symbols_row+2, column=0, columnspan=len(blacklist_fields),
        sticky=W, padx=14, pady=(0, 4))

    # ──────────────────────────────────────────────
    # Tab 2: CAD 文件要求
    # ──────────────────────────────────────────────
    tab_cad = ttk.Frame(nb)
    nb.add(tab_cad, text="  CAD文件要求  ")

    ttk.Label(tab_cad, text="按类别配置必须提供的CAD文件类型",
              font=theme.get_font('small'), foreground="gray").grid(
        row=0, column=0, columnspan=len(_CAD_TYPES)+1, sticky=W, padx=14, pady=(10, 4))

    for j, ctype in enumerate(_CAD_TYPES):
        ttk.Label(tab_cad, text=ctype, font=theme.get_font('heading'),
                  anchor=CENTER, width=8).grid(row=1, column=j+1, padx=10, pady=4)

    cad_vars = {}
    cat_required_cfg = business.get('category_required_cad', {})
    for row_i, cat_val in enumerate(cat_values, 2):
        ttk.Label(tab_cad, text=cat_val, font=theme.get_font('normal'),
                  width=8, anchor=E).grid(row=row_i, column=0, padx=(14, 6), pady=8)
        cad_vars[cat_val] = {}
        required_types = cat_required_cfg.get(cat_val, [])
        for col_i, ctype in enumerate(_CAD_TYPES):
            var = ttk.BooleanVar(value=ctype in required_types)
            cad_vars[cat_val][ctype] = var
            ttk.Checkbutton(tab_cad, variable=var,
                            bootstyle="primary-round-toggle").grid(
                row=row_i, column=col_i+1, padx=10, pady=6)

    ttk.Label(tab_cad, text="STP 包含 .stp 和 .step 两种后缀",
              font=theme.get_font('small'), foreground="gray").grid(
        row=len(cat_values)+2, column=0, columnspan=len(_CAD_TYPES)+1,
        sticky=W, padx=14, pady=(10, 0))

    # ──────────────────────────────────────────────
    # Tab 3: 项目与材质
    # ──────────────────────────────────────────────
    tab_proj = ttk.Frame(nb)
    nb.add(tab_proj, text="  项目与材质  ")

    _, get_projects = _make_tag_list_widget(
        tab_proj, theme, business.get('valid_projects', []), 0, "有效项目名：")
    _, get_materials = _make_tag_list_widget(
        tab_proj, theme, business.get('common_materials', []), 1, "常用材质：")

    # ──────────────────────────────────────────────
    # Tab 4: 输出命名
    # ──────────────────────────────────────────────
    tab_naming = ttk.Frame(nb)
    nb.add(tab_naming, text="  输出命名  ")

    naming = business.get('output_naming', {})
    naming_fields = [
        ("日期格式：",           "date_format",        "%m%d", "如 %m%d → 0327，%Y%m%d → 20250327"),
        ("日期↔项目名分隔符：",   "date_name_sep",      " ",    "默认为空格"),
        ("项目名↔改进原因分隔符：","name_reason_sep",   "",     "默认无"),
        ("改进原因↔类别分隔符：",  "reason_category_sep","——",  "默认——"),
        ("输出目录名：",          "output_folder",      "输出", "生成文件夹的名称"),
    ]
    naming_vars = {}
    for row_i, (label, key, default, hint) in enumerate(naming_fields):
        ttk.Label(tab_naming, text=label, font=theme.get_font('normal')).grid(
            row=row_i, column=0, sticky=E, padx=10, pady=10)
        var = ttk.StringVar(value=naming.get(key, default))
        naming_vars[key] = var
        ttk.Entry(tab_naming, textvariable=var, width=20,
                  font=theme.get_font('normal')).grid(
            row=row_i, column=1, sticky=W, padx=6, pady=10)
        ttk.Label(tab_naming, text=hint, font=theme.get_font('small'),
                  foreground="gray").grid(row=row_i, column=2, sticky=W, padx=4)

    # 预览区域
    ttk.Separator(tab_naming, orient=HORIZONTAL).grid(
        row=len(naming_fields), column=0, columnspan=3, sticky=EW, padx=10, pady=(20, 10))
    ttk.Label(tab_naming, text="预览效果：", font=theme.get_font('normal')).grid(
        row=len(naming_fields)+1, column=0, sticky=E, padx=10, pady=4)
    preview_var = ttk.StringVar()
    preview_label = ttk.Label(tab_naming, textvariable=preview_var,
                              font=theme.get_font('normal'), foreground="blue")
    preview_label.grid(row=len(naming_fields)+1, column=1, columnspan=2, sticky=W, padx=6, pady=4)

    def update_preview(*args):
        from datetime import datetime
        date_str = datetime.now().strftime(naming_vars['date_format'].get() or "%m%d")
        project = "TS1000"
        reason = "改进原因示例"
        category = "加工件"
        sep1 = naming_vars['date_name_sep'].get()
        sep2 = naming_vars['name_reason_sep'].get()
        sep3 = naming_vars['reason_category_sep'].get()
        folder = naming_vars['output_folder'].get() or "输出"
        preview = f"{folder}/{date_str}{sep1}{project}{sep2}{reason}{sep3}{category}/"
        preview_var.set(preview)

    for var in naming_vars.values():
        var.trace_add('write', update_preview)
    update_preview()

    # ──────────────────────────────────────────────
    # Tab 5: 模板路径
    # ──────────────────────────────────────────────
    tab_tpl = ttk.Frame(nb)
    nb.add(tab_tpl, text="  模板路径  ")

    in_tpl_var  = ttk.StringVar(value=cfg.get("input_template",  ""))
    out_tpl_var = ttk.StringVar(value=cfg.get("output_template", ""))
    cat_file_var = ttk.StringVar(value=cfg.get("category_file",  ""))

    def pick_tpl(var):
        path = create_file_picker(win, "选择模板", [("Excel文件", "*.xlsx")],
                                   str(config_mgr.resolve_path("config/")))
        if path:
            from pathlib import Path
            try:
                rel = Path(path).relative_to(config_mgr.resolve_path("assets/"))
                var.set("config/" + str(rel))
            except ValueError:
                var.set(path)

    def pick_json(var):
        path = create_file_picker(win, "选择JSON文件", [("JSON文件", "*.json")],
                                   str(config_mgr.resolve_path("config/")))
        if path:
            from pathlib import Path
            try:
                rel = Path(path).relative_to(config_mgr.resolve_path("assets/"))
                var.set("config/" + str(rel))
            except ValueError:
                var.set(path)

    for row_i, (label, var, cmd) in enumerate([
        ("输入模板：",    in_tpl_var,   lambda: pick_tpl(in_tpl_var)),
        ("输出模板：",    out_tpl_var,  lambda: pick_tpl(out_tpl_var)),
        ("类别配置文件：", cat_file_var, lambda: pick_json(cat_file_var)),
    ]):
        ttk.Label(tab_tpl, text=label, font=theme.get_font('normal')).grid(
            row=row_i, column=0, sticky=E, padx=10, pady=10)
        ttk.Entry(tab_tpl, textvariable=var, width=36,
                  font=theme.get_font('normal')).grid(
            row=row_i, column=1, padx=6, pady=10)
        ttk.Button(tab_tpl, text="浏览…", command=cmd,
                   bootstyle="secondary-outline").grid(row=row_i, column=2, padx=4)

    # ──────────────────────────────────────────────
    # 底部按钮（始终固定在窗口底部）
    # ──────────────────────────────────────────────
    btn_bar = ttk.Frame(win)
    btn_bar.pack(fill=X, padx=12, pady=10)

    def do_save():
        # 1. 用户配置
        new_cfg = {
            "input_template":  in_tpl_var.get().strip(),
            "output_template": out_tpl_var.get().strip(),
            "category_file":   cat_file_var.get().strip(),
            "theme":           cfg.get("theme", "litera"),
            "check_config": {
                field: [ct for ct, v in types.items() if v.get()]
                for field, types in chk_vars.items()
            }
        }
        config_mgr.save_user_config(new_cfg)

        # 2. 业务规则
        biz_data = dict(business)
        biz_data['valid_projects']   = get_projects()
        biz_data['common_materials'] = get_materials()

        # 更新其他符号
        if 'char_classes' not in biz_data:
            biz_data['char_classes'] = {}
        biz_data['char_classes']['其他符号'] = other_symbols_var.get().strip()

        biz_data['field_check_rules'] = {
            field: {
                cat_val: {
                    'required':  d['required'].get(),
                    'blacklist': d['blacklist'].get(),
                    'unique':    d['unique'].get(),
                }
                for cat_val, d in cat_dict.items()
            }
            for field, cat_dict in matrix_vars.items()
        }
        biz_data['category_required_cad'] = {
            cat_val: [ct for ct in _CAD_TYPES if cad_vars[cat_val][ct].get()]
            for cat_val in cat_values
        }
        biz_data['output_naming'] = {
            key: var.get() for key, var in naming_vars.items()
        }

        try:
            biz_path = config_mgr.resolve_path("config/business_rules.json")
            with open(biz_path, "w", encoding="utf-8") as f:
                json.dump(biz_data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror("错误", f"业务规则保存失败：{e}", parent=win)
            return

        # 重新加载配置使其立即生效
        config_mgr.load_all_configs()

        messagebox.showinfo("保存成功", "配置已保存并生效。\n\n如果使用MCP工具，请重启MCP服务器以应用新配置。", parent=win)
        win.destroy()

    def do_reset():
        if messagebox.askyesno("恢复默认", "确定恢复默认配置吗？", parent=win):
            from config.defaults import DEFAULT_USER_CONFIG
            in_tpl_var.set(DEFAULT_USER_CONFIG["input_template"])
            out_tpl_var.set(DEFAULT_USER_CONFIG["output_template"])
            cat_file_var.set(DEFAULT_USER_CONFIG["category_file"])
            for field, types in chk_vars.items():
                for ct, var in types.items():
                    var.set(ct in DEFAULT_USER_CONFIG["check_config"].get(field, []))

    ttk.Button(btn_bar, text="保存",     command=do_save,     bootstyle="success").pack(side=RIGHT, padx=4)
    ttk.Button(btn_bar, text="恢复默认", command=do_reset,    bootstyle="warning-outline").pack(side=RIGHT, padx=4)
    ttk.Button(btn_bar, text="取消",     command=win.destroy, bootstyle="secondary-outline").pack(side=RIGHT, padx=4)
