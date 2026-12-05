---
name: xpert-7709037511326863158
description: " 触发：发布门店排班计划、门店排班与工时工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511326863158"
  s2: "门店排班与工时工作流"
  s3: "发布门店排班计划"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 发布门店排班计划

> 二级工作流「门店排班与工时工作流」· 三级任务「发布门店排班计划」· tid `7709037511326863158` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **重发边界与双突发缺口诊断准确** — 准确界定12-08~12-12共96槽冻结、仅重发12-13~12-14周末窗口（距开店14h）；精准核算出3名流感病假6槽/48.0h + 周六客流+35%（SH 680→918、CD 520→702）与O2O+40%新增7槽/48.0h…
2. **劳动合规L1-L4门禁与拦截核验准确** — v1.1全员32人L1-L4违规数为0；且显式检出并拦截至少5项关键违规/冲突候选（SH-E05缺大件认证、SH-E07缺闭店权限、SH-E10 L1间隔10.5h<11h、CD-E12兼职4h/24h红线与缺O2O权限、CD-E13周日7…
3. **加班与外援审批五要素审计准确** — 按EMG-03逐单审计OT-01~OT-08：确认7单五要素全过，准确检出OT-20251212-07（SH-E10）因单签越权（缺区域经理联签）且核准4h<8h被驳回禁用，v1.1实排审批闭环率达100.0%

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

- 本地安装：`cp -r xpert-skills/7709037511326863158 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511326863158/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
