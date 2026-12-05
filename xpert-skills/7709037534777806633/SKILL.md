---
name: xpert-7709037534777806633
description: "内部控制与审计工作流是「财务/内控」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖控制识别与矩阵维护、控制测试与缺陷评估、整改计划制定、整改效果验证与审计报告的全链路质量门禁。 触发：验证控制整改效果、内部控制与审计工作流、内审经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534777806633"
  s2: "内部控制与审计工作流"
  s3: "验证控制整改效果"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 验证控制整改效果

> 二级工作流「内部控制与审计工作流」· 三级任务「验证控制整改效果」· tid `7709037534777806633` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

内部控制与审计工作流是「财务/内控」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖控制识别与矩阵维护、控制测试与缺陷评估、整改计划制定、整改效果验证与审计报告的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **验证范围与双窗口界定正确** — 按附件01/VC-01：验证对象=CTRL-POS-01门店POS折扣权限分级审批控制（关联AUD-2025-118）；整改前基线窗=2025-10-01~12-31对应V1矩阵、整改后验证窗=2026-02-01~02-28对应V2矩阵（…
2. **分层总体与样本量确定** — 按VC-02：分层=门店(5)×岗位(3)×折扣类型(4)=60层；每层抽样数=min(层内总体,10)，不足10全查；整改前总体8,282笔/样本594笔，整改后总体2,758笔/样本554笔
3. **自主上限与需审批判定** — 按附件05：V1自主上限店长30%/收银主管15%/收银员5%，V2收紧为20%/10%/0%；V2收银员任何折扣均需审批；折扣率超自主上限即需审批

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

- 本地安装：`cp -r xpert-skills/7709037534777806633 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534777806633/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
