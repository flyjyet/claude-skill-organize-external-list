---
name:organize-external-list
description: 检查用户提交的输入，并生成格式化的下单文件
	当用户输入"帮我整理清单"，"下单"，"拆单"，"下单x套"等词时触发
---

## 总体要求
用户必须提交文件，如果没有则要求用户提交文件，按照/references/input.md向用户展示输入应满足的要求
如果不满足，不往下一步，等待用户提供文件后再继续

## 工作流

### 第一步 文件格式检查
调用ai-order-processor mcp工具validate_order_folder,并向用户展示结果
如果不满足，不往下一步，等待用户提供正确格式的文件后再继续

### 第二步 文件内容检查
检查用户目录下的excel文件，如果是.xls格式，则将其转换为.xlsx格式
调用ai-order-processor mcp工具validate_order_excel,并向用户展示结果
如果不满足，不往下一步，等待用户提供正确内容的文件后再继续

### 第三步 生成预览并进入计划模式
调用ai-order-processor mcp工具process_order_data,并向用户展示结果