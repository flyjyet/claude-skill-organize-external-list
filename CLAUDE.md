# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 项目概述

这是一个 Python 桌面工具 + MCP 服务器，用于处理制造业零件下单清单。它对文件夹中的 Excel 文件和 CAD 文件进行校验，然后生成分类输出的 Excel 文件并复制对应的 CAD 文件。

## 开发环境搭建

```bash
cd ai-order-tool

# 安装 GUI/应用依赖
pip install -r requirements.txt

# 安装 MCP 服务器依赖
pip install -r mcp_requirements.txt

# 直接运行 GUI 应用
python src/main.py

# 运行 MCP 服务器
python mcp_start.py
```

## 打包 Windows 可执行文件

```bash
cd ai-order-tool
pyinstaller --clean --noconfirm "AI下单清单整理.spec"
# 打包完成后：手动将 config/ 目录复制到 dist/AI下单清单整理/ 中
```

`config/` 目录**有意从 PyInstaller 打包中排除**，运行时必须与 `.exe` 放在同一目录下。

## 架构说明

### 双接口设计

GUI 和 MCP 服务器两个接口共享 `src/core/` 中相同的业务逻辑：

```
src/ui/        （GUI：tkinter + ttkbootstrap，在后台线程中运行核心逻辑）
src/mcp_tools/ （MCP 服务器：5 个工具，向 Claude 暴露相同的核心逻辑）
    ↓ 均调用 ↓
src/core/      （validator.py、processor.py、file_handler.py）
    ↓ 依赖 ↓
src/config/    （ConfigManager 单例，路径解析）
src/models/    （数据类：ValidationResult、CategoryResult、ProcessResult）
src/utils/     （用于黑名单和数量字段的正则表达式构建器）
```

### 三步处理流程

1. **`validate_folder()`** — 校验输入文件夹中是否恰好有一个 `.xlsx`/`.xls` 文件，且文件名以合法项目名开头（如 `TS1000`、`TS2000`、`V15`、`V20`）
2. **`validate_excel()`** — 检查必填字段、唯一性约束、字符黑名单，以及每个零件对应 CAD 文件是否存在
3. **`process_excel_data()`** — 对零件进行分类（加工件/钣金/塑料件/外购件），按类别生成输出 Excel，并复制对应 CAD 文件

输出目录结构：
```
输出/
  MMDD 项目名——加工件/
    MMDD 项目名——加工件.xlsx
    001 零件A.pdf / .stp / .dwg
  MMDD 项目名——钣金/
    ...
```

### 配置系统

`ConfigManager`（`src/config/manager.py` 中的单例）按以下优先级解析配置目录：
1. `ASSETS_DIR` 环境变量
2. 打包后 `.exe` 的同级目录
3. 开发时的项目根目录

`config/` 目录中的关键配置文件：
- **`business_rules.json`** — 各类别的字段校验矩阵、CAD 要求、合法项目名、黑名单字符、输出命名格式
- **`categories.json`** — 将备注关键词映射到规范类别名称
- **`input_template.xlsx`** / **`output_template.xlsx`** — Excel 模板
- **`config.json`**（自动生成）— 用户运行时设置

### MCP 工具（共 5 个）

在 `src/mcp_tools/tools.py` 中定义，由 `src/mcp_tools/mcp_server.py` 路由：
- `validate_order_folder`
- `validate_order_excel`
- `process_order_data`
- `get_current_config`
- `convert_xls_to_xlsx`

该 MCP 服务器由 `organize-external-list` Claude 技能调用（详见 `SKILL.md`）。

### XLS 格式支持

`.xls`（Excel 97-2003）文件在处理前使用 `xlrd` 在内存中转换为 `.xlsx`。`validate_excel()` 步骤会自动触发此转换。详见 `src/core/validator.py`。

## 核心业务规则

定义于 `config/business_rules.json`：
- 合法项目前缀：`TS1000`、`TS2000`、`V15`、`V20`
- 常用材料：`6061`、`SUS304`、`POM`、`45`、`PEEK`、`ABS`
- 各类别 CAD 文件要求：加工件/钣金 需要 PDF+STP+DWG；塑料件 仅需 STP
- 输入列 `编号` 在输出中重命名为 `图号`

## 测试

无自动化测试框架。手动测试用例记录于 `ai-order-tool/测试计划.md`（共 9 个测试类别）。可通过对 `references/examples/` 中的示例数据启动 GUI 或 MCP 服务器来手动测试。
