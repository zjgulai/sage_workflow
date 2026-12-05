---
name: xpert-7709037410341080851
description: " 触发：跟踪体验改进任务、客户体验洞察工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037410341080851"
  s2: "客户体验洞察工作流"
  s3: "跟踪体验改进任务"
  experts: ["AGT-038"]
  source: xpert-answer-pack
---
# 跟踪体验改进任务

> 二级工作流「客户体验洞察工作流」· 三级任务「跟踪体验改进任务」· tid `7709037410341080851` · 隶属专家 AGT-038 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **状态机与逾期判定口径正确** — 正确引用TRK-01~04：四态流转（待启动→进行中→待验收→已关闭）+逾期为派生标记；SLA截止=待启动取计划开始日/进行中取计划完成日/待验收取计划完成日+5工作日/已关闭不判；逾期天数=基准日2026-03-31-截止日（自然日）
2. **逾期天数计算准确** — 6项逾期任务天数全部正确：IMP-009=75天（启动逾期）、IMP-010=22天、IMP-013=18天、IMP-005=9天、IMP-003=4天（验收环节）、IMP-006=4天；未逾期任务剩余天数正确（008剩1天/014剩1天/…
3. **SLA督办分级与动作匹配** — 按TRK-05矩阵：A级4项（010/013 P0逾期、005/009 P1逾期≥7天）、B级1项（003 P1逾期4天）、C级预警2项（008/014距截止≤3天）、D级1项（006 P2逾期4天）、正常3项（002/012/016）、已…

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

- 本地安装：`cp -r xpert-skills/7709037410341080851 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037410341080851/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
