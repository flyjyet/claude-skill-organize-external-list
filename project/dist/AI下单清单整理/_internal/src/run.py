"""启动脚本 - 设置正确的导入路径"""
import sys
import os

# 将 src 目录添加到 Python 路径
if getattr(sys, 'frozen', False):
    # 打包后的环境
    base_path = os.path.join(sys._MEIPASS, 'src')
else:
    # 开发环境
    base_path = os.path.dirname(os.path.abspath(__file__))

sys.path.insert(0, base_path)

# 导入并运行主程序
if __name__ == '__main__':
    if len(sys.argv) >= 2:
        from ui.cli import run_cli
        folder = sys.argv[1]
        qty = int(sys.argv[2]) if len(sys.argv) >= 3 else None
        run_cli(folder, qty)
    else:
        from ui.gui.main_window import run_main_window
        run_main_window()
