---
name: xpert-7709037520256814884
description: "客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。 触发：计算客户生命周期价值、客户分层与画像工作流、客户分层运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520256814884"
  s2: "客户分层与画像工作流"
  s3: "计算客户生命周期价值"
  experts: ["AGT-034", "AGT-006"]
  source: xpert-answer-pack
---
# 计算客户生命周期价值

> 二级工作流「客户分层与画像工作流」· 三级任务「计算客户生命周期价值」· tid `7709037520256814884` · 隶属专家 AGT-034, AGT-006 · 状态 ready

## 技能说明

客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **CLV公式链完整执行** — 按LC-003/005/006/007/009逐项计算：有效订单数（退款剔除）、历史净贡献（Σ金额×(1-退款率)×贡献率）、段月均净贡献、剩余月数（段末-当前+1含当月）、到达概率（连乘流失率）、预测净贡献（×孩次系数）、CLV=历史+预…
2. **退款单口径处理正确** — 6笔退款单（BB-0001/0004/0005/0007/0009/0016）不计入有效GMV与净贡献，但计入订单数；有效订单2840笔、总订单2846笔
3. **月龄段与阶段判定正确** — 按基准日宝宝月龄归11段：孕期-9~-1（负月龄）/新生儿0~6/婴幼7~24/学龄前25~60/>60超龄；订单月龄=基准月龄-下单月距月数差，备孕-12~-9月按S01归类；边界CU-003(-1月S03)/CU-004(0月S04)、…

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

- 本地安装：`cp -r xpert-skills/7709037520256814884 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520256814884/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
