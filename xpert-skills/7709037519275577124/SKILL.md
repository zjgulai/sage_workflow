---
name: xpert-7709037519275577124
description: " 触发：记录内部控制缺陷、内部控制与审计工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519275577124"
  s2: "内部控制与审计工作流"
  s3: "记录内部控制缺陷"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 记录内部控制缺陷

> 二级工作流「内部控制与审计工作流」· 三级任务「记录内部控制缺陷」· tid `7709037519275577124` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **登记范围与编号完整性** — 覆盖2025Q4全部24项缺陷（DEF-2025-001~024），编号按发现日期顺序唯一编号；发现来源五类齐全（内审10/巡检5/自查3/监控4/监管2）；不漏登、不合并、不跨季度混入
2. **定级矩阵口径正确** — 正确使用DEF-02两因素矩阵：影响档=涉及金额（≥50万高/10~50万中/<10万低），可能性档=频次≥5或（设计缺陷且关键控制点）为高、频次3~4或设计缺陷为中、其余为低；矩阵：高影响×高/中可能=重大、中影响×高可能=重大、高影响×…
3. **定级结果正确** — 定级分布=重大6/重要9/一般9；重大=DEF-001/004/007/009/015/023；重要=DEF-006/011/012/016/017/018/019/021/022；一般=DEF-002/003/005/008/010/01…

## 文件地图

| 路径 | 内容 |
|---|---|
| `examples/prompt.txt` | 提示词全文 + 附件清单 |
| `references/task.md` | 任务档案（场景摘要/关键数字） |
| `references/rubric.md` | 评分标准（判分点 × 7 维） |
| `references/golden.md` | 理想执行步骤 + 黄金回复 |
| `references/meta.json` | 结构化元数据 |
| `references/doubao.md` | 豆包实测评级与输出节选 |
| `assets/inputs/` | 输入附件原文件 |
| `assets/deliverables/` | 黄金交付物样例 |

## 安装与复用

本目录是标准 Agent Skill 包（SKILL.md + references/ + assets/）。

- 本地安装：`cp -r xpert-skills/7709037519275577124 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519275577124/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
