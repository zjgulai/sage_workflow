---
name: xpert-7709037543706251027
description: "商家清退工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核查、清退级别判定、未结订单识别、待结款项计算、保证金处置、流程节点与清退方案输出的全链路质量门禁。 触发：生成商家清退方案、商家清退工作流、清退专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037543706251027"
  s2: "商家清退工作流"
  s3: "生成商家清退方案"
  experts: ["AGT-024", "AGT-027"]
  source: xpert-answer-pack
---
# 生成商家清退方案

> 二级工作流「商家清退工作流」· 三级任务「生成商家清退方案」· tid `7709037543706251027` · 隶属专家 AGT-024, AGT-027 · 状态 ready

## 技能说明

商家清退工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核查、清退级别判定、未结订单识别、待结款项计算、保证金处置、流程节点与清退方案输出的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **主动退出触发条件核验正确** — 15家均须先确认主动退出申请；标准触发11家、附条件触发4家；附条件判例为M-08、M-09、M-12、M-13
2. **清退级别判定正确** — L1快速协商4家、L2标准协商8家、L3审慎协商3家；L3为M-08、M-09、M-12
3. **保证金年限系数适用正确** — 经营月数≥36为1.00、24~35为0.95、12~23为0.88、0~11为0.80；分布为4/4/4/3家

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

- 本地安装：`cp -r xpert-skills/7709037543706251027 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037543706251027/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
