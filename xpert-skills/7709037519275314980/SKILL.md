---
name: xpert-7709037519275314980
description: "转化率优化工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「页面流量与行为数据就绪」启动，编排漏斗分析、转化障碍识别、实验假设制定与复盘验证的原子Skill，交付可量化、可验证的页面转化优化结论。 触发：识别页面转化障碍、转化率优化工作流、CRO专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519275314980"
  s2: "转化率优化工作流"
  s3: "识别页面转化障碍"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 识别页面转化障碍

> 二级工作流「转化率优化工作流」· 三级任务「识别页面转化障碍」· tid `7709037519275314980` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

转化率优化工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「页面流量与行为数据就绪」启动，编排漏斗分析、转化障碍识别、实验假设制定与复盘验证的原子Skill，交付可量化、可验证的页面转化优化结论。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **漏斗口径与基准比对正确** — 按MOB-01/02：链路S0购物车→S1确认订单→S2提交订单→S3支付发起→S4支付完成会话级严格嵌套；S0=48,000、S1=30,178、S2=20,563、S3=17,556、S4=14,647；逐级率62.9%/68.1%/8…
2. **断点定位与阶段分级正确** — 按MOB-06达成度分档：四阶段达成度96.8%/94.6%/94.9%/92.7%均判观察、累计89.7%观察；首要断点=达成度最低的S3→S4支付完成环节（83.4% vs 基准90.0%）；识别S1→S2流失量最大（9,615会话）
3. **回放聚类解读正确且边界清晰** — 样本n=2,400、覆盖率15.5%≥10%下限；六聚类计数与占比：C1反复横跳624(26.0%)、C3字段反复修改528(22.0%)、C2长停顿432(18.0%)、C4报错流失384(16.0%)、C5比价跳出288(12.0%)、…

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

- 本地安装：`cp -r xpert-skills/7709037519275314980 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519275314980/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
