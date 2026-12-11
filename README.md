# Excel 电子表格工作台（xlsx-workbench）

一个原创的中文 AI 技能：让 AI 助手专业地处理 Excel 电子表格——体检、清洗、分析、做报表、查公式、格式转换。

An original AI skill (Chinese edition) that lets an AI assistant work with Excel spreadsheets professionally: inspect, clean, analyze, build reports, audit formulas, and convert formats.

![封面图](images/封面图.png)

## 功能 / Features

| 能力 / Capability | 说明 / Description |
| --- | --- |
| 体检 `inspect` | 看清工作表结构、表头位置、合并单元格、公式与数据质量问题 / Inspect sheet structure, headers, merged cells, formulas and data-quality issues |
| 清洗 `clean` | 去空格、删空行、去重，文本型数字/日期转规范格式，输出清洗报告 / Trim, drop empty rows, dedupe, normalize text numbers/dates, with a cleaning report |
| 分析 `analyze` | 按分类汇总合计、条数、均值、占比、最大最小值 / Group-by sums, counts, averages, shares, min/max |
| 做报表 `build` | 从 CSV 生成带标题、表头样式、合计公式、分类汇总与图表的专业报表 / Build a styled report workbook from CSV with totals, group summaries and charts |
| 公式审计 `audit` | 找出 #REF! 等报错公式与连续行内不一致的公式 / Find broken formulas (#REF! etc.) and inconsistent formulas in a column |
| 转换 `convert` | xlsx 与 csv 互转 / Convert between xlsx and csv |

![报表效果](images/示意图-报表效果.png)

## 使用流程 / Workflow

![使用流程](images/示意图-使用流程.png)

## 安装说明 / Installation

**智能体一键安装 / Agent install**：把本仓库地址发给 Muse（或其他智能体），它会按仓库根目录 `AGENT-INSTALL.md` 与 `skill.json` 自动完成安装。Send this repository URL to Muse (or another agent) and it installs automatically following `AGENT-INSTALL.md` and `skill.json`.


### 方式一：作为 Muse 技能安装（推荐）/ Option 1: Install as a Muse skill (recommended)

1. 下载本仓库（Code → Download ZIP），解压得到 `xlsx-workbench` 文件夹。
2. 把整个文件夹放到 Muse 的自定义技能目录：`~/workspace/custom-skills/xlsx-workbench/`。
3. 确认文件夹里有 `SKILL.md`（技能主文件）。Muse 会自动发现这个技能。
4. 在对话里把 Excel 表格发给 Muse，用中文说清想要的结果，例如「帮我看看这张表有什么问题」「按地区汇总金额画个柱状图」，Muse 会按技能流程处理并交付新文件。

1. Download this repository (Code → Download ZIP) and unzip it to get the `xlsx-workbench` folder.
2. Place the whole folder in Muse's custom-skills directory: `~/workspace/custom-skills/xlsx-workbench/`.
3. Make sure `SKILL.md` (the skill entry file) is present. Muse discovers the skill automatically.
4. Send Muse a spreadsheet in chat and describe the result you want in plain words; Muse follows the skill workflow and delivers a new file.

### 方式二：直接运行工具脚本 / Option 2: Run the tool script directly

需要 Python 3.9+ 与 openpyxl / Requires Python 3.9+ and openpyxl:

```bash
pip install openpyxl
python3 scripts/xlsx_tool.py demo -o 演示.xlsx
python3 scripts/xlsx_tool.py build templates/sample_data.csv --title 销售报表 --group-by 地区 --sum 金额 --chart bar
python3 scripts/test_xlsx_tool.py   # 自测，全部通过即环境正常 / self-test; all passing means the setup works
```

详细中文说明见 `使用说明.txt`；实测记录见 `测试记录.md`。
See `使用说明.txt` for the full Chinese guide and `测试记录.md` for the test record.

## 约定 / Conventions

- 修改一律另存新文件，不覆盖原文件 / Always save to a new file; never overwrite the original
- 汇总数字用公式而非写死值，改明细自动更新 / Totals are formulas, not hard-coded values, so edits propagate
- 交付前重开文件验证公式与图表 / Reopen the file to verify formulas and charts before delivery

## 结构 / Layout

```
SKILL.md                    技能主文件 / skill entry file
使用说明.txt                中文使用说明 / Chinese user guide
测试记录.md                 实测记录 / test record
scripts/xlsx_tool.py        核心工具 / core tool
scripts/test_xlsx_tool.py   自测脚本 / self-test script
references/                 公式配方、排版规范 / formula recipes & formatting guide
templates/sample_data.csv   示例数据 / sample data
examples/演示报表.xlsx       成品示例 / sample report
images/                     封面图与示意图 / cover & diagrams
```

本仓库为 AI 原创技能，代码与文案均为原创编写。
This repository is an original AI-authored skill; all code and copy are original work.
