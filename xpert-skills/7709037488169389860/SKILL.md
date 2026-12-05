---
name: xpert-7709037488169389860
description: "转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。 触发：制定转化实验假设、转化率优化工作流、CRO实验经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488169389860"
  s2: "转化率优化工作流"
  s3: "制定转化实验假设"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 制定转化实验假设

> 二级工作流「转化率优化工作流」· 三级任务「制定转化实验假设」· tid `7709037488169389860` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **析因设计结构完整正确** — 因素A=券门槛{满199/满299/满399}×因素B=券面额{减30/减50}=3×2全因子6个处理单元格+对照C0无券=7单元格；7路均分各1/7、同用户恒见同单元格；不得退回单变量AB或多版本择一比选
2. **主效应与交互效应假设分别陈述** — 门槛主效应（边际8.50/7.90/7.30单调下降，相邻各0.60pp）、面额主效应（+0.60pp）、交互效应γ=(A1B2-A1B1)-(A3B2-A3B1)=+1.20pp分别成条陈述，且交互有方向性判据（γ>0协同/γ≤0证伪）
3. **漏斗基线复核准确** — 合格会员224,000（占UV 280,000的80%，日均8,000）、支付订单14,336、p0=6.40%；设备分层移动端6.10% vs PC/其他7.34%；等级V1 5.60%/V2 7.20%/V3 8.27%；周CVR 6.…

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

- 本地安装：`cp -r xpert-skills/7709037488169389860 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488169389860/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
