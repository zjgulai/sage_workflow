# lute-skills-create

`lute-skills-create` 是一个 Skill 生产力工具集，整合了技能创建（lute-skills-creator）、质量评估（lute-skills-eval）和优化（lute-skills-opt）的完整闭环。基于 Universal Skill Schema 标准，支持 Iron Law Testing 和 CSO 优化，适用于 Claude、Kimi、Cursor 及 GPT/MiniMax 桥接。

## 核心组件

| 组件 | 目录 | 功能 |
|------|------|------|
| lute-skills-creator | `skills/lute-skills-creator/` | 创建标准化 Skill（含 Iron Law Testing、CSO 优化） |
| lute-skills-eval | `skills/lute-skills-eval/` | 六维度质量评估 |
| lute-skills-opt | `skills/lute-skills-opt/` | 基于评估报告的自动优化 |

## 安装

### Claude Code

项目级安装：

```bash
mkdir -p .claude/skills
cp -R lute-skills-create .claude/skills/
```

用户级安装：

```bash
mkdir -p ~/.claude/skills
cp -R lute-skills-create ~/.claude/skills/
```

安装后可直接用：

```text
/lute-skills-create
```

也可以让 agent 在你提到“创建 skill、写 SKILL、frontmatter、openskills、发布 skill”等需求时自动匹配调用。

### Cursor / 兼容工具

若需手动安装，可将 `skills/lute-skills-creator/`、`skills/lute-skills-eval/`、`skills/lute-skills-opt/` 复制到对应工具的项目级或用户级 skills 目录。

## 为什么当前仓库可直接安装

本仓库采用「仓库根说明文件 + Skills 目录」的结构：

```text
.
├── README.md
├── LICENSE
├── .gitignore
└── skills/
    ├── lute-skills-creator/
    │   ├── SKILL.md
    │   ├── references/
    │   └── scripts/
    ├── lute-skills-eval/
    │   └── SKILL.md
    └── lute-skills-opt/
        └── SKILL.md
```

每个 Skill 目录名与 `SKILL.md` 中的 `name` 字段保持一致，符合 Universal Skill Schema 规范。

## 使用

本工具集适用于以下场景：

- 创建新的 Agent Skill / Claude Skill
- 评估 Skill 质量（六维度评分）
- 优化 Skill 结构（自动修复 + 人机协作）
- 修改 `SKILL.md`、frontmatter、安装说明
- 将现有流程、规范或文档提炼为可复用 Skill

主要命令：

| 命令 | 功能 |
|------|------|
| `/lute-skills-creator` | 创建/优化 Skill（含 Iron Law Testing、CSO） |
| `/lute-skills-eval /path/to/skill` | 评估 Skill 质量 |
| `/lute-skills-opt /path/to/report` | 根据评估报告优化 |

## 发布检查

在发布前，建议通过以下流程：

1. **创建**: 使用 `lute-skills-creator` 创建或修改 Skill
2. **评估**: 运行 `lute-skills-eval /path/to/skill` 生成评估报告
3. **优化**: 运行 `lute-skills-opt /path/to/report` 执行优化
4. **验证**: 确保评分 >= 85 分且无 error 级别问题

## 许可证

见 [LICENSE](LICENSE)。
