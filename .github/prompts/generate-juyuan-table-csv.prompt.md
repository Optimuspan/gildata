---
name: 生成聚源表结构CSV
description: "输入一个表名并生成字段匹配 CSV 和样例数据 CSV 文件"
agent: 聚源表结构CSV助手
argument-hint: "输入表名，例如 AShareTypeCode"
model: GPT-5 (copilot)
---
为用户输入的单个表名生成字段匹配 CSV 和样例数据 CSV。

要求：
- 直接调用工作区脚本 `scripts/generate_juyuan_table_csv.py`。
- 成功时返回字段匹配 CSV 输出路径、样例 CSV 输出路径、命中的需求文档文件和 sheet、字段匹配数量、样例行数。
- 失败时返回清晰的失败原因，不要泛泛而谈。
