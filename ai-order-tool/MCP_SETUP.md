# MCP Server 配置指南

## 1. Claude Desktop 配置

### Windows 配置文件位置
```
%APPDATA%\Claude\claude_desktop_config.json
```

### 配置内容
在 `claude_desktop_config.json` 中添加：

```json
{
  "mcpServers": {
    "ai-order-processor": {
      "command": "python",
      "args": [
        "mcp_start.py"
      ],
      "cwd": "C:/Users/jiangyeting/.claude/skills/organize-external-list/ai-order-tool"
    }
  }
}
```

### 应用配置
1. 编辑配置文件
2. 重启 Claude Desktop
3. 在对话中测试：`列出可用的工具`

---

## 2. 可用的 MCP Tools

### validate_order_folder
验证文件夹结构和Excel文件名格式

**示例对话**：
```
用户: 帮我验证这个文件夹：C:/Users/jiangyeting/Desktop/测试数据/TS2000
Claude: [自动调用 validate_order_folder]
```

### validate_order_excel
验证Excel内容（必填字段、字符规则、数据格式）

**示例对话**：
```
用户: 检查这个Excel是否符合规范：C:/path/to/TS2000--xxx.xlsx
Claude: [自动调用 validate_order_excel]
```

### process_order_data
处理下单清单，生成分类输出

**示例对话**：
```
用户: 处理这个清单，生成10套：C:/path/to/TS2000--xxx.xlsx
Claude: [自动调用 validate_order_excel 验证]
       [自动调用 process_order_data 处理]
```

---

## 3. 测试验证

### 方法1：使用 MCP Inspector（推荐）
```bash
# 安装
npm install -g @modelcontextprotocol/inspector

# 测试
cd C:/Users/jiangyeting/.claude/skills/organize-external-list/ai-order-tool
mcp-inspector python -m src.mcp.server
```

### 方法2：在 Claude Desktop 中测试
1. 配置并重启 Claude Desktop
2. 发送测试消息：
   - "列出可用的工具"
   - "验证文件夹：[你的测试路径]"
   - "处理Excel：[你的测试路径]，数量：5"

---

## 4. 故障排查

### 问题：Claude Desktop 无法识别 MCP Server
**解决方案**：
1. 检查配置文件路径是否正确
2. 检查 `cwd` 路径是否存在
3. 检查 Python 是否在 PATH 中
4. 查看 Claude Desktop 日志

### 问题：工具调用失败
**解决方案**：
1. 检查文件路径是否正确（使用绝对路径）
2. 检查配置文件是否存在（assets/business_rules.json 等）
3. 检查 Python 依赖是否安装（openpyxl, mcp）

---

## 5. 使用示例

### 完整工作流
```
用户: 我有一个下单文件夹在 C:/测试/TS2000，帮我处理一下

Claude: 好的，让我先验证文件夹结构。
       [调用 validate_order_folder]

       验证通过！找到Excel文件：TS2000--夹爪材质改进.xlsx

       现在验证Excel内容...
       [调用 validate_order_excel]

       内容验证通过！发现1个警告：
       - 第5行材质 "AL6061" 不在常用材质列表中

       请问需要生成多少套？

用户: 10套

Claude: 好的，开始处理...
       [调用 process_order_data]

       处理完成！
       输出目录：C:/测试/TS2000/输出/0327 TS2000--夹爪材质改进
       - 机加工：5个零件，15个CAD文件
       - 钣金：3个零件，9个CAD文件
```

---

## 6. 与 GUI 工具的关系

- **GUI 工具**：适合普通用户手动操作
- **MCP Server**：适合 AI 自动化调用
- **共享代码**：两者使用相同的业务逻辑（src/core/）

可以同时使用两种方式，互不影响。
