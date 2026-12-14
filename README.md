# AI-for-Science-Flow

[中文](#中文) | [English](#english)

## 中文

一个面向科研日常的 skill 仓库，用来沉淀、共享和复用能够真正改善工作流的小工具。每个 skill 只解决一类明确的问题，把可复用的操作说明、脚本和参考文档封装在一起，让重复劳动更少、结果更稳定、经验更容易传递。

这里不追求大而全的“万能助手”，更希望把一个具体环节做好：数据转换、批量画图、谱图处理、文献整理、文件归档、实验记录。只要能让科研工作流更顺一点，都欢迎贡献。

### 仓库约定

- 一个 skill 对应一个独立目录；
- 每个 skill 自包含，尽量不依赖仓库外的脚本；
- 不提交原始数据、临时输出、个人路径或密钥；
- 说明中写清楚适用场景、输入输出、依赖和限制。

### 目录结构

```text
AI-for-Science-Flow/
├── README.md
└── skills/
    └── <skill-name>/
        ├── SKILL.md
        ├── agents/
        ├── references/
        ├── scripts/
        └── assets/
```

`agents/`、`references/`、`scripts/`、`assets/` 均为可选目录，按需要添加。

### 如何贡献一个 skill

1. Fork 本仓库并新建分支。
2. 在 `skills/` 下创建新的子目录，例如 `skills/my-skill/`。
3. 编写 `SKILL.md`，至少包含：
   - 名称和一句话简介；
   - 适用场景与不适用场景；
   - 输入、输出和依赖；
   - 使用步骤或示例；
   - 已知限制。
4. 将脚本放在 `scripts/`，参考文档放在 `references/`，模板或素材放在 `assets/`。
5. 在本文档的 Skills 部分登记新 skill。
6. 本地验证后提交 Pull Request，并说明改动内容和验证方式。

### Skills

#### origin-batch-plot

根据已有的 Origin 项目模板批量生成新样品的图。

适用场景：

- 已经有一张调好格式的 Origin 图，例如光谱、XRD、动力学曲线、柱状图或堆叠图；
- 需要把新数据按照相同样式画出来；
- 需要一次处理多个样品或条件。

核心功能：

- 读取 `.opju` 模板中的工作表、图形和数据集绑定；
- 检查新数据文件与模板列结构是否兼容；
- 按样品创建项目文件夹并导入数据；
- 保持原图的坐标轴、线型、颜色、字体和图层设置；
- 保存前核对图形、数据列和文件夹结构。

不适用：

- 从零设计新的图样式；
- 不使用 Origin，或没有模板项目的场景；
- 只需要一次性导出一张图片。

环境要求：Windows、Origin（COM 接口可用）、PowerShell、Python 3。

安装方式：

```powershell
Copy-Item -Recurse skills\origin-batch-plot "$HOME\.codex\skills\origin-batch-plot"
```

#### process-tq-activity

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

[运行说明](skills/process-tq-activity/SKILL.md) · [输入格式与取谱规则](skills/process-tq-activity/references/data-format.md)

## English

A repository for small, reusable skills that improve day-to-day research workflows. Each skill focuses on one well-defined task and packages the instructions, scripts, and references needed to make that task repeatable, reliable, and easy to share.

The goal is not to build an all-in-one assistant, but to do specific steps well: data conversion, batch plotting, spectral processing, literature organization, file management, experiment records, and more. Contributions that make a research workflow smoother are welcome.

### Repository Guidelines

- One skill per directory;
- Keep each skill self-contained and avoid dependencies on files outside the repository;
- Do not commit raw data, temporary outputs, personal paths, or secrets;
- Document the intended use, inputs and outputs, dependencies, and limitations.

### Directory Structure

```text
AI-for-Science-Flow/
├── README.md
└── skills/
    └── <skill-name>/
        ├── SKILL.md
        ├── agents/
        ├── references/
        ├── scripts/
        └── assets/
```

`agents/`, `references/`, `scripts/`, and `assets/` are optional and should be added only when needed.

### Contributing a Skill

1. Fork this repository and create a new branch.
2. Create a new subdirectory under `skills/`, for example `skills/my-skill/`.
3. Write `SKILL.md`, including at least:
   - the skill name and a one-sentence description;
   - when to use it and when not to use it;
   - inputs, outputs, and dependencies;
   - usage steps or examples;
   - known limitations.
4. Put scripts in `scripts/`, reference material in `references/`, and templates or assets in `assets/`.
5. List the new skill in the Skills section of this README.
6. Validate the skill locally, then open a Pull Request describing the change and how it was verified.

### Skills

#### origin-batch-plot

Generate plots for new samples from an existing Origin project template.

When to use:

- An Origin plot with the desired formatting already exists, such as a spectrum, XRD pattern, kinetic curve, bar chart, or stacked plot;
- New data should be plotted with the same style;
- Multiple samples or conditions need to be processed in one batch.

Core capabilities:

- Read worksheets, graphs, and dataset bindings from the `.opju` template;
- Check whether new data files are compatible with the template column structure;
- Create a project folder per sample and import the data;
- Preserve axis settings, line styles, colors, fonts, and layer settings;
- Verify graphs, data columns, and folder structure before saving.

Not suitable for:

- Designing a new figure style from scratch;
- Workflows that do not use Origin or have no template project;
- One-off image exports.

Requirements: Windows, Origin with COM automation available, PowerShell, and Python 3.

Installation:

```powershell
Copy-Item -Recurse skills\origin-batch-plot "$HOME\.codex\skills\origin-batch-plot"
```

#### process-tq-activity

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

[Usage](skills/process-tq-activity/SKILL.md) · [Input format and spectrum selection](skills/process-tq-activity/references/data-format.md) (in Chinese)
