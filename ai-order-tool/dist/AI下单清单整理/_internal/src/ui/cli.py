"""CLI界面"""
import sys
from config.manager import get_config_manager
from core.validator import validate_folder, validate_excel
from core.processor import process_excel_data


def run_cli(folder_path: str, quantity: int = None):
    """运行CLI模式"""
    config_mgr = get_config_manager()
    all_config = config_mgr.load_all_configs()

    print("\n" + "=" * 50)
    print("  第一步: 文件夹检查")
    print("=" * 50)

    result = validate_folder(folder_path, all_config['business'])
    if not result.passed:
        for e in result.errors:
            print(f"  [错误] {e}")
        sys.exit(1)

    print(f"  [OK] 项目: {result.project_name}")
    print(f"  [OK] Excel: {result.excel_path}")

    print("\n" + "=" * 50)
    print("  第二步: Excel内容验证")
    print("=" * 50)

    result2 = validate_excel(result.excel_path, all_config['user']['check_config'],
                             all_config['categories'], all_config['business'], all_config['user'])
    for w in result2.warnings:
        print(f"  [警告] {w}")
    if not result2.passed:
        for e in result2.errors:
            print(f"  [错误] {e}")
        sys.exit(1)

    print("  [OK] 内容验证通过")

    if quantity is None:
        try:
            quantity = int(input("\n  请输入下单套数: "))
        except (ValueError, EOFError):
            print("  [错误] 套数必须为整数")
            sys.exit(1)

    if quantity <= 0:
        print("  [错误] 套数必须大于0")
        sys.exit(1)

    print("\n" + "=" * 50)
    print(f"  第三步: 生成下单资料 (×{quantity}套)")
    print("=" * 50)

    proc_result = process_excel_data(result.excel_path, quantity, all_config)

    print("\n" + "=" * 50)
    print("  完成")
    print("=" * 50)
    print(f"  输出目录: {proc_result.output_path}")

    total_parts = total_cad = 0
    for cat, cat_result in proc_result.categories.items():
        total_parts += cat_result.count
        total_cad += cat_result.cad_files
        print(f"  {cat}: {cat_result.count} 个零件，CAD {cat_result.cad_files} 个")

    print(f"  合计: {total_parts} 个零件，{total_cad} 个CAD文件")
