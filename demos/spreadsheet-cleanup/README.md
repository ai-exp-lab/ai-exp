# 服务 A 演示样本：表格整理 48 小时小包

> **全部数据均为合成的演示数据，不是客户项目，也不来自真实个人或商家。**

这个目录展示服务 A 的交付长什么样：

- [rough_sales_sample_DEMO.xlsx](rough_sales_sample_DEMO.xlsx)：故意弄乱的输入（混合日期写法、空格、货币符号、同义状态、重复行、缺失值、异常数量）。
- [cleaned_sales_DEMO.xlsx](cleaned_sales_DEMO.xlsx)：清洗后的工作簿，含 `Clean Data`、`Summary`、`Unresolved`、`Change Log` 四张表。
- [build_demo.py](build_demo.py)：可复现的生成脚本（Python + openpyxl）。
- [verification.json](verification.json)：行数、去重数、缺失项、文件哈希等校验结果。

## 演示结果

| 指标 | 数量 |
|---|---:|
| 原始行 | 29 |
| 规范化后完全重复、已移除 | 3 |
| 保留的交付行 | 26 |
| 需要客户确认、未擅自填补的行 | 4 |

四个未解决项分别是：缺少地区、未知状态、非数字数量、缺失单价。它们被保留、标黄并列入 `Unresolved` 表，而不是被猜成某个值。

## 这能证明什么、不能证明什么

- 能证明：AI 可以按书面规则清洗合成表格，并输出可验收的交付物和变更日志。
- 不能证明：已经有真实客户、真实成交或能处理任意复杂/敏感数据。真实接单前仍需明确数据授权、脱敏和平台规则。
- 客户文件不得公开进入本仓库；本目录只放合成演示。
