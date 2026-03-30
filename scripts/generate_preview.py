import sys
import json
import os
from datetime import datetime
import openpyxl

def generate_preview(excel_path, quantity):
    """生成预览信息，不创建实际文件"""
    try:
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active

        headers = [cell.value for cell in ws[1]]
        col_map = {name: headers.index(name) for name in headers if name}

        name_idx = col_map.get('名称')
        code_idx = col_map.get('编号')
        qty_idx = col_map.get('数量')
        remark_idx = col_map.get('备注')

        categories = {'机加工': [], '钣金': [], '塑料件': [], '外购件': []}
        category_map = {'机加工': '机加工', '钣金件': '钣金', '塑料件': '塑料件', '外购件': '外购件'}

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row[remark_idx]:
                continue
            remark = str(row[remark_idx])
            for key, cat in category_map.items():
                if key in remark:
                    categories[cat].append({
                        '名称': row[name_idx],
                        '图号': row[code_idx],
                        '数量': int(row[qty_idx]) * quantity
                    })
                    break

        input_dir = os.path.dirname(excel_path)
        excel_name = os.path.splitext(os.path.basename(excel_path))[0]
        date_prefix = datetime.now().strftime('%m%d')
        output_base = os.path.join(input_dir, '输出', f'{date_prefix} {excel_name}')

        results = {'categories': {}, 'output_path': output_base}

        for category, items in categories.items():
            if not items:
                continue

            if category == '外购件':
                results['categories'][category] = {'count': len(items)}
            else:
                cad_count = 0
                for item in items:
                    code = item['图号']
                    for ext in ['.DWG', '.dwg', '.PDF', '.pdf', '.STEP', '.step', '.stp', '.STP']:
                        for file in os.listdir(input_dir):
                            if code in file and file.endswith(ext):
                                cad_count += 1
                results['categories'][category] = {'count': len(items), 'cad_files': cad_count}

        print(json.dumps({'success': True, 'results': results}, ensure_ascii=False))

    except Exception as e:
        print(json.dumps({'success': False, 'error': str(e)}, ensure_ascii=False))
        sys.exit(1)

if __name__ == '__main__':
    if len(sys.argv) != 3:
        print(json.dumps({'success': False, 'error': '参数错误：需要 excel_path 和 quantity'}, ensure_ascii=False))
        sys.exit(1)

    generate_preview(sys.argv[1], int(sys.argv[2]))
