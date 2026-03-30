## 格式化输出下单资料

### 输出格式

使用模板 `assets/output_template.xlsx`


### 调用脚本

```bash
python scripts/generate_output.py <excel_file_path> <quantity>
```

**参数：**
- `excel_file_path`：通过验证的输入 Excel 文件路径
- `quantity`：下单套数

**返回 JSON：**
```json
{
  "success": true,
  "results": {
    "output_path": "输出目录路径",
    "categories": {
      "机加工": {"count": 零件数, "cad_files": CAD文件数},
      "钣金": {"count": 零件数, "cad_files": CAD文件数},
      "塑料件": {"count": 零件数, "cad_files": CAD文件数},
      "外购件": {"count": 零件数, "files": ["文件路径"]}
    }
  }
}
```

### 目录结构

由脚本决定