# Excel 电子表格工作台（xlsx-workbench）

一个原创的中文 AI 技能：让 AI 助手专业地处理 Excel 电子表格——体检、清洗、分析、做报表、查公式、格式转换。

![封面图](images/封面图.png)

## 功能

| 能力 | 说明 |
| --- | --- |
| 体检 `inspect` | 看清工作表结构、表头位置、合并单元格、公式与数据质量问题 |
| 清洗 `clean` | 去空格、删空行、去重，文本型数字/日期转规范格式，输出清洗报告 |
| 分析 `analyze` | 按分类汇总合计、条数、均值、占比、最大最小值 |
| 做报表 `build` | 从 CSV 生成带标题、表头样式、合计公式、分类汇总与图表的专业报表 |
| 公式审计 `audit` | 找出 #REF! 等报错公式与连续行内不一致的公式 |
| 转换 `convert` | xlsx 与 csv 互转 |

![报表效果](images/示意图-报表效果.png)

## 使用流程

![使用流程](images/示意图-使用流程.png)

## 快速开始

需要 Python 3.9+ 与 openpyxl：

```bash
pip install openpyxl
python3 scripts/xlsx_tool.py demo -o 演示.xlsx
python3 scripts/xlsx_tool.py build templates/sample_data.csv --title 销售报表 --group-by 地区 --sum 金额 --chart bar
python3 scripts/test_xlsx_tool.py   # 自测，全部通过即环境正常
```

作为 Muse 技能使用时，把本文件夹放入 `~/workspace/custom-skills/`，AI 会按 `SKILL.md` 的流程工作；详细说明见 `使用说明.txt`。

## 约定

- 修改一律另存新文件，不覆盖原文件
- 汇总数字用公式而非写死值，改明细自动更新
- 交付前重开文件验证公式与图表

## 结构

```
SKILL.md                    技能主文件
使用说明.txt                中文使用说明
scripts/xlsx_tool.py        核心工具
scripts/test_xlsx_tool.py   自测脚本
references/                 公式配方、排版规范
templates/sample_data.csv   示例数据
examples/演示报表.xlsx       成品示例
images/                     封面图与示意图
```

本仓库为 AI 原创技能，代码与文案均为原创编写。
