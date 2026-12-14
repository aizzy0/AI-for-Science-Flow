---
name: process-tq-activity
description: Process TQ Analyst peak-area Excel exports and a temperature program for SSCR, FSCR, NH3 oxidation or NO oxidation. 用于按温度段选取末三张完整谱，计算逐谱浓度、催化转化率、选择性和产物净生成量，生成 Excel 汇总及取谱记录。
---

# TQ 催化活性数据处理

每个批次使用一套温程、一种反应和一份标定文件。适用于已经导出峰面积、连续采谱并标记 bypass 的稳态实验。原始光谱解析、峰积分、标定拟合、瞬态动力学分析和自动判稳超出本工具范围。

## 运行前

1. 确认批次目录、反应类型和本地标定文件。缺少哪一项就询问哪一项。以用户指定的反应为准，温程表可能留有旧标签。
2. 核对[输入格式和取谱规则](references/data-format.md)。批次目录中应有一份 `temperature-program*.xlsx` 温程表和每个样品一份 TQ 峰面积表（`.xlsx` 或 `.xls`）。确认连续采谱覆盖各段末尾。
3. 首次使用时，把 [标定模板](assets/calibration.example.json) 复制到仓库以外。填写 `calibration_version` 和 NH3、NO、N2O、NO2 的系数 `[a, b]`，浓度（ppm）按 `a × 峰面积² + b × 峰面积` 计算。系数须与仪器和积分方法匹配。禁止猜测、代填或借用其他批次的系数。

## 调用

使用 Python 3.10 或更高版本，在本目录执行。脚本依赖 openpyxl 和 xlrd，无需启动 Excel。也可从其他目录通过脚本绝对路径运行。

```shell
python -m pip install -r requirements.txt
python scripts/process_activity.py "<批次目录>" --reaction "NH3氧化" --calibration "<本地标定文件.json>"
```

| 反应参数 | 汇总指标 |
| --- | --- |
| `SSCR`、`FSCR` | NOₓ 转化率、N₂ 选择性、N₂O 和 NO₂ 净生成量 |
| `NH3氧化` 或 `NH3-oxidation` | NH₃ 转化率、N₂ 选择性、NO、N₂O 和 NO₂ 净生成量 |
| `NO氧化` 或 `NO-oxidation` | NO 转化率、N₂O 和 NO₂ 净生成量 |

若温程表使用其他文件名、有多份程序表或多个有效工作表，用 `--program "temperature-program.xlsx" --sheet "批次A"` 指定。样品匹配不唯一时，先确认对应关系，再补充 `--sample-file "Sample-A/Support=A.xlsx"`，可重复使用。需要更改输出位置时使用 `--output-parent "<输出父目录>"`。

## 核对并交付

- 检查退出状态。遇到错误时，报告具体文件、样品、单元格或温度段，保留输入，不能用零填补缺测值或跨段补谱。
- 成功后，按终端实际路径交付 `TQ_merged_output_processed.xlsx`（逐谱峰面积和浓度）与 `转化率_all.xlsx`（样品页、汇总、取谱记录）。默认在批次下新建 `处理结果`，重名时依次使用 `处理结果_002` 等。
- 说明使用的反应类型、样品数、温度段数和标定版本。每段末三张完整谱的均值代表该段，是否达到稳态须由实验者判断。
- 输出可能含原始文件路径、样品名和带标定系数的公式。仅向用户交付结果，不把本地标定、实验数据或输出提交到公开仓库。
