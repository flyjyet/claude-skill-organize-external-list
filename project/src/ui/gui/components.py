"""可复用UI组件"""
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import filedialog


def create_labeled_entry(parent, label: str, var, theme, row: int, browse_cmd=None, readonly=False):
    """创建带标签的输入框"""
    ttk.Label(parent, text=label, font=theme.get_font('normal')).grid(
        row=row, column=0, sticky=E, padx=12, pady=8)

    state = "readonly" if readonly else "normal"
    entry = ttk.Entry(parent, textvariable=var, width=theme.get_size('entry_width'),
                      font=theme.get_font('normal'), state=state)
    entry.grid(row=row, column=1, sticky=EW, padx=12, pady=8)

    if browse_cmd:
        ttk.Button(parent, text="浏览…", command=browse_cmd, bootstyle="secondary-outline").grid(
            row=row, column=2, padx=4, pady=8)

    return entry


def create_file_picker(parent, title: str, filetypes, initialdir=None):
    """创建文件选择对话框"""
    return filedialog.askopenfilename(parent=parent, title=title, filetypes=filetypes, initialdir=initialdir)


def create_folder_picker(parent, title: str = "选择文件夹"):
    """创建文件夹选择对话框"""
    return filedialog.askdirectory(parent=parent, title=title)


def create_log_widget(parent, theme, row: int):
    """创建日志显示组件"""
    ttk.Label(parent, text="运行日志：", font=theme.get_font('normal')).grid(
        row=row, column=0, sticky=NE, padx=12, pady=(8, 0))

    frame = ttk.Frame(parent)
    frame.grid(row=row, column=1, columnspan=2, padx=12, pady=(8, 0))

    text = ttk.Text(frame, width=theme.get_size('log_width'), height=theme.get_size('log_height'),
                    font=theme.get_font('monospace'), state=DISABLED)
    scroll = ttk.Scrollbar(frame, command=text.yview, bootstyle="round")
    text.config(yscrollcommand=scroll.set)

    text.pack(side=LEFT)
    scroll.pack(side=RIGHT, fill=Y)

    theme.apply_log_tags(text)

    return text
