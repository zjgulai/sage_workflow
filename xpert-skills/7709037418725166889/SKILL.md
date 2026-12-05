---
name: xpert-7709037418725166889
description: "客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。 触发：计算客户生命周期价值、客户分层与画像工作流、客户分层运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037418725166889"
  s2: "客户分层与画像工作流"
  s3: "计算客户生命周期价值"
  experts: ["AGT-034", "AGT-006"]
  source: xpert-answer-pack
---
# 计算客户生命周期价值

> 二级工作流「客户分层与画像工作流」· 三级任务「计算客户生命周期价值」· tid `7709037418725166889` · 隶属专家 AGT-034, AGT-006 · 状态 ready

## 技能说明

客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **CLV模型规则完整执行** — 对80名存量会员按CLV-001~008逐项计算：有效订单数（已退款单剔除）、历史净贡献（GMV−退货−权益成本−物流补贴）、活跃月数（月数差+1）、月均净贡献、活跃度三档、T=Σr×频次系数查表，最终年度CLV=历史净贡献+月均净贡献×T
2. **净贡献公式口径正确** — 逐单按GMV−退货金额−权益成本−物流补贴计算并加总：全量GMV 186,816.13元−退货16,752.68元−权益13,415.14元−物流5,588.03元=历史净贡献151,060.28元；权益/物流成本按下单渠道率入账
3. **有效订单与退款口径正确** — 已退款21笔不计有效订单数但计订单总数与活跃月数；部分退货24笔计有效订单；MB-003有效订单0→T=0，MB-015年内5单中2笔已退款按口径处理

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

- 本地安装：`cp -r xpert-skills/7709037418725166889 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037418725166889/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
