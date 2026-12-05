---
name: xpert-7709037538740457257
description: " 触发：筛选高风险客户、客户流失预警与召回工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538740457257"
  s2: "客户流失预警与召回工作流"
  s3: "筛选高风险客户"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 筛选高风险客户

> 二级工作流「客户流失预警与召回工作流」· 三级任务「筛选高风险客户」· tid `7709037538740457257` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **预警名单范围与索引完整性** — 正确识别LL-2025Q4-W01流失预警名单共480人（高风险300人、中风险180人），逐条使用客户编号、会员等级、生命周期阶段、流失风险评分、风险等级、最近购买距今天数、近90天订单数、近90天GMV、首选联系渠道与证据位置建立索引，…
2. **五项剔除规则执行** — 正确识别可触达227人、剔除253人；剔除原因分布：黑名单36、客诉处理中42、已召回成功64、在途订单未完成66、无效联系方式45；每客户命中维度数0-5。
3. **剔除原因优先级归因** — 正确按优先级黑名单>客诉处理中>已召回成功>在途订单未完成>无效联系方式对复合命中客户归因：复合命中84人，归因数与原始命中数差值=被更高优先级归因数（如黑名单原始命中36人、归因36人）。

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

- 本地安装：`cp -r xpert-skills/7709037538740457257 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538740457257/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
