---
name: picarro-water-isotope
description: 处理 Picarro CRDS 水同位素（δ18O / δD）原始 CSV 的完整工作流：数据清洗、标样识别与校准、换针与标黄质控、可用度评分、生成“日期+结果.xlsx”与问题报告。当用户要求处理 Picarro/L2140/水同位素原始数据、生成或检查同位素结果表、排查标样/换针/标黄逻辑、审计输出与参考文件的差异、或讨论本项目的置信度评分时使用。
---

# Picarro 水同位素处理

## 概述

把 Picarro Coordinator 导出的原始 CSV 自动处理成与人工 Excel 流程一致的“结果.xlsx”（Sheet1 明细 + Sheet2 汇总 + 校准图），并输出可用度评分与问题报告。程序为 Python（tkinter GUI + openpyxl），可打包为单文件 exe。

## 运行方式

- 源码 GUI：`python app_entry.py`
- 源码批处理：`python picarro_process.py <CSV或目录...>`
- 后台 JSON 报告模式：`python picarro_process.py --report-json --config-file <cfg> <CSV...>`
- exe：若本机存在，位于 `桌面\软件\Picarro水同位素处理.exe`（`--worker` 为 exe 内置后台模式）

## 核心流程

1. 读取 F(δ18O)、G(δD)、K(样品名) 三列；样品名去空格；编码 UTF-8→GB18030→容错。
2. 删除开头无名称水行（默认 10 针）；删除中部无名称异常行并提示。
3. 同一名称连续 7 针识别为标样，删除每组第 1 针；后 3 针有空位则整组删除。
4. 每组取后 4 针为候选、默认取后 3 针，计算 D/F/H/I；超标时按换针规则调整。
5. 每个标样块 3 组齐全、R²（4 位显示值）≥0.9999、调整后不再标黄才可用；按块校准样品。
6. 生成 Sheet1（公式与图表）与 Sheet2（两位小数汇总 + A/H/I 标黄）。
7. 输出“源文件日期+结果.xlsx”、问题报告 txt/json、批次汇总与日志。

## 处理规则（必须逐条一致）

读取 `references/rules.md`：包含步骤 1~13 的完整规则、换针/标黄/校准/Sheet2 细节与边界情况。

## 可用度评分

读取 `references/confidence.md`：分维度、分块、非线性评分；常规流程偏离（块数、针数不同）只提示不扣分。

## 审计与验证

用 `scripts/audit_outputs.py` 检查一批结果文件的内部一致性（均值/SD、校准、标黄规则执行）：

```bash
$env:PIC_AUDIT_DIR="结果目录"; $env:PIC_AUDIT_JSON="out.json"; python scripts/audit_outputs.py
```

审计项：按 Sheet1 公式引用针重算均值/标准差与 Sheet2 对比；按标样块重算回归系数与样品校准值对比；按规则逐格审计标黄。

## 隐私红线

- 不得把真实测量数据、样品名、结果文件或含个人路径的配置提交到公开仓库/上传；
- 对外发布包必须使用中性默认路径（如 `结果`）并去除本机路径；
- 证据类文档只保留统计结论，不保留可识别批次的具体标识。
