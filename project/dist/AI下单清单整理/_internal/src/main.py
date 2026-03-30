"""
下单清单整理工具 - 入口文件
用法: python main.py [文件夹路径] [套数]
功能: 检查输入 → 验证Excel → 生成分类下单资料
双击运行时自动打开图形界面
"""
import sys


def main():
    """主入口"""
    if len(sys.argv) >= 2:
        # CLI 模式
        from ui.cli import run_cli
        folder = sys.argv[1]
        qty = int(sys.argv[2]) if len(sys.argv) >= 3 else None
        run_cli(folder, qty)
    else:
        # GUI 模式
        from ui.gui.main_window import run_main_window
        run_main_window()


if __name__ == '__main__':
    main()
