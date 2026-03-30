"""主窗口 - 现代化界面"""
import os
import threading
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import messagebox
from config.manager import get_config_manager
from core.validator import validate_folder, validate_excel, _convert_xls_to_xlsx
from core.processor import process_excel_data
from .theme import ThemeManager
from .components import create_labeled_entry, create_folder_picker, create_log_widget
from .settings_window import open_settings_window


def run_main_window(init_folder=None, init_qty=None):
    """运行主窗口"""
    config_mgr = get_config_manager()
    all_config = config_mgr.load_all_configs()
    theme = ThemeManager(all_config['theme'])

    root = ttk.Window(themename=theme.get_theme_name())
    root.title(theme.get_app_title())
    root.resizable(False, False)

    # 变量
    folder_var = ttk.StringVar(value=init_folder or "")
    qty_var = ttk.IntVar(value=init_qty or 1)
    output_path_holder = [None]

    # 顶部标题栏
    header = ttk.Frame(root, bootstyle="primary")
    header.grid(row=0, column=0, columnspan=3, sticky=EW)

    ttk.Label(header, text=theme.get_app_title(), font=theme.get_font('title'),
              bootstyle="inverse-primary").pack(side=LEFT, padx=20, pady=12)

    ttk.Button(header, text="⚙ 设置", bootstyle="light",
               command=lambda: open_settings_window(root, config_mgr, theme)).pack(side=RIGHT, padx=12, pady=8)

    # 文件夹选择
    def pick_folder():
        path = create_folder_picker(root)
        if path:
            folder_var.set(path)

    create_labeled_entry(root, "📁 下单文件夹：", folder_var, theme, 1, pick_folder, readonly=True)

    # 套数输入
    ttk.Label(root, text="🔢 下单套数：", font=theme.get_font('normal')).grid(
        row=2, column=0, sticky=E, padx=12, pady=8)
    ttk.Spinbox(root, from_=1, to=9999, textvariable=qty_var, width=20,
                font=theme.get_font('normal')).grid(row=2, column=1, sticky=W, padx=12, pady=8)

    # 分隔线
    ttk.Separator(root, orient=HORIZONTAL, bootstyle="secondary").grid(
        row=3, column=0, columnspan=3, sticky=EW, padx=12, pady=8)

    # 日志区
    log_text = create_log_widget(root, theme, 4)

    def log(msg, tag=None):
        log_text.config(state=NORMAL)
        log_text.insert(END, msg + "\n", tag)
        log_text.see(END)
        log_text.config(state=DISABLED)

    # 进度条
    progress = ttk.Progressbar(root, mode=INDETERMINATE, length=420, bootstyle="primary-striped")
    progress.grid(row=5, column=0, columnspan=3, padx=12, pady=(8, 4))

    # 按钮
    btn_frame = ttk.Frame(root)
    btn_frame.grid(row=6, column=0, columnspan=3, pady=(4, 16))

    run_btn = ttk.Button(btn_frame, text="  开始生成  ", bootstyle="success")
    run_btn.pack(side=LEFT, padx=4)

    open_btn = ttk.Button(btn_frame, text="打开输出目录", bootstyle="info-outline", state=DISABLED)
    open_btn.pack(side=LEFT, padx=4)

    def do_run():
        folder = folder_var.get().strip()
        if not folder:
            messagebox.showwarning("提示", "请先选择下单文件夹", parent=root)
            return

        try:
            qty = qty_var.get()
            if qty <= 0:
                raise ValueError
        except:
            messagebox.showerror("错误", "套数必须为正整数", parent=root)
            return

        log_text.config(state=NORMAL)
        log_text.delete("1.0", END)
        log_text.config(state=DISABLED)

        run_btn.config(state=DISABLED)
        open_btn.config(state=DISABLED)
        progress.start()

        def worker():
            try:
                all_cfg = config_mgr.load_all_configs()

                log("══ 第一步: 文件夹检查 ══", "head")
                result = validate_folder(folder, all_cfg['business'])
                if not result.passed:
                    for e in result.errors:
                        log(f"[错误] {e}", "err")
                    log("验证失败", "err")
                    return

                log(f"[OK] 项目: {result.project_name}", "ok")
                log(f"[OK] Excel: {os.path.basename(result.excel_path)}", "ok")

                # 统一在此处处理xls转换，后续验证和处理只接受xlsx
                excel_path = result.excel_path
                if excel_path.lower().endswith('.xls') and not excel_path.lower().endswith('.xlsx'):
                    log("正在转换 .xls 文件...", "ok")
                    try:
                        excel_path = _convert_xls_to_xlsx(excel_path)
                        log(f"[OK] 已转换为: {os.path.basename(excel_path)}", "ok")
                    except Exception as e:
                        log(f"[错误] 文件转换失败: {e}", "err")
                        log("验证失败", "err")
                        return

                log("══ 第二步: Excel内容验证 ══", "head")
                result2 = validate_excel(excel_path, all_cfg['user']['check_config'],
                                         all_cfg['categories'], all_cfg['business'], all_cfg['user'])
                for w in result2.warnings:
                    log(f"[警告] {w}", "warn")
                if not result2.passed:
                    for e in result2.errors:
                        log(f"[错误] {e}", "err")
                    log("验证失败", "err")
                    return

                log("[OK] 内容验证通过", "ok")

                log(f"══ 第三步: 生成下单资料 (×{qty}套) ══", "head")
                proc_result = process_excel_data(excel_path, qty, all_cfg)
                output_path_holder[0] = proc_result.output_path

                log("══ 完成 ══", "head")
                log(f"  输出目录: {proc_result.output_path}")
                total_parts = total_cad = 0
                for cat, cat_result in proc_result.categories.items():
                    total_parts += cat_result.count
                    total_cad += cat_result.cad_files
                    log(f"  {cat}: {cat_result.count} 个零件，CAD {cat_result.cad_files} 个", "ok")
                log(f"  合计: {total_parts} 个零件，{total_cad} 个CAD文件", "ok")

                root.after(0, lambda: open_btn.config(state=NORMAL))

            except Exception as ex:
                log(f"[错误] {ex}", "err")
            finally:
                root.after(0, lambda: (progress.stop(), run_btn.config(state=NORMAL)))

        threading.Thread(target=worker, daemon=True).start()

    run_btn.config(command=do_run)
    open_btn.config(command=lambda: os.startfile(output_path_holder[0]) if output_path_holder[0] else None)

    root.mainloop()
