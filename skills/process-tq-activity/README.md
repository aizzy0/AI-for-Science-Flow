# process-tq-activity

[中文](#中文) | [English](#english)

## 中文

批量处理 TQ Analyst 导出的峰面积数据，按样品和温度汇总催化活性。

**适用场景**

- 开展标准 SCR、快速 SCR、NH₃ 氧化或 NO 氧化稳态实验。
- 已连续采谱并标记旁路（bypass），备有温程表和仪器标定系数。

**核心功能**

- 将每张谱的峰面积换算为 NH₃、NO、N₂O 和 NO₂ 浓度。
- 选取旁路末三张谱和各温度段末三张完整谱，分别计算平均浓度。
- 按反应类型计算转化率、N₂ 选择性和产物净生成量。
- 导出逐谱浓度表和活性汇总表，保留 Excel 公式、取谱行号和采集时间。

**不适用**

- 原始光谱积分、标定曲线拟合或自动判稳。
- 采谱中断的实验或瞬态分析。

**环境要求**　Python 3.10 及以上版本、openpyxl、xlrd。无需安装 Excel。

**安装方式**　在仓库根目录运行以下命令。若已有同名文件夹，请先将其移至其他位置备份。

```powershell
python -m pip install -r skills\process-tq-activity\requirements.txt
New-Item -ItemType Directory -Force "$HOME\.codex\skills" | Out-Null
Copy-Item -Recurse skills\process-tq-activity "$HOME\.codex\skills\process-tq-activity"
```

[运行说明](SKILL.md) · [输入格式与取谱规则](references/data-format.md)

## English

Process TQ Analyst peak areas in batches and summarize catalytic activity by sample and temperature.

**When to use**

- You run steady-state tests for standard SCR, fast SCR, NH₃ oxidation or NO oxidation.
- You have continuous spectra with a marked bypass, a temperature program and instrument-specific calibration coefficients.

**Core capabilities**

- Convert peak areas to NH₃, NO, N₂O and NO₂ concentrations for each spectrum.
- Average the last three bypass spectra and the last three complete spectra of each temperature stage separately.
- Calculate conversion, N₂ selectivity and net product formation as applicable to each reaction.
- Export two Excel workbooks with concentrations, activity summaries, formulas, source rows and acquisition times.

**Not suitable for**

- Peak integration, calibration fitting or automatic detection of steady state.
- Interrupted acquisitions or transient analysis.

**Requirements**

Python 3.10+, openpyxl and xlrd. Excel is optional.

**Installation**

Run from the repository root. Move any existing copy to a backup location first.

```powershell
python -m pip install -r skills\process-tq-activity\requirements.txt
New-Item -ItemType Directory -Force "$HOME\.codex\skills" | Out-Null
Copy-Item -Recurse skills\process-tq-activity "$HOME\.codex\skills\process-tq-activity"
```

[Usage](SKILL.md) · [Input format and spectrum selection](references/data-format.md) (in Chinese)
