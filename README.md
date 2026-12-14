# AI-for-Science-Flow

改善科研工作流的小 skill 集合。

## Skills

| Skill | 说明 | 路径 |
|---|---|---|
| `origin-batch-plot` | 根据已有 Origin `.opju` 模板批量导入新数据并复现图样式 | [`skills/origin-batch-plot`](skills/origin-batch-plot) |

## 安装

将 `skills/` 下的 skill 目录复制到 Agent 的 skills 目录，例如：

```powershell
Copy-Item -Recurse skills\origin-batch-plot "$HOME\.codex\skills\origin-batch-plot"
```

## 目录结构

```text
skills/
└── origin-batch-plot/
    ├── SKILL.md
    ├── agents/
    ├── references/
    └── scripts/
```

每个 skill 独立成目录，包含自己的 `SKILL.md` 和所需脚本、参考文档。
