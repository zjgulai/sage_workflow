---
name: xpert-7709037497002692395
description: "指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。 触发：梳理经营指标血缘、指标体系与经营看板工作流、指标治理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497002692395"
  s2: "指标体系与经营看板工作流"
  s3: "梳理经营指标血缘"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 梳理经营指标血缘

> 二级工作流「指标体系与经营看板工作流」· 三级任务「梳理经营指标血缘」· tid `7709037497002692395` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **双口径基数复算与总差异正确** — 独立从附件01+04复算并核对附件03：BI导出GMV $18,310.27、售后净额 $2,234.97（¥15,868.29）、净退货率12.21%；财务结算GMV $16,855.76、售后净额 $2,876.88（¥20,425.8…
2. **数仓ETL数据质量缺陷（DQ-01/DQ-02）精准定位** — 通过比对附件01明细、附件02 SQL代码与附件03导出，定位DQ-01（漏过滤2笔中文'已取消'订单CB-202511-0152 €26.95/$29.61、CB-202511-0198 $260.10，虚增GMV +$289.71）及D…
3. **BP-01 退款时点差量化与双向拆分正确** — 准确识别并拆分双向时间窗差异：BP-01a（2025-10尾单在11月入账6笔，仅财务计入 +$277.44）与BP-01b（2025-11黑五网一单在12-01~12-05入账8笔，仅BI计入 -$435.40），净差-$157.96 U…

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

- 本地安装：`cp -r xpert-skills/7709037497002692395 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497002692395/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
