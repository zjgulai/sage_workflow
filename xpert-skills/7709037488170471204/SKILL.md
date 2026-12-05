---
name: xpert-7709037488170471204
description: "年度预算与滚动预测工作流是「财务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖年度预算编制、分渠道收入预测、滚动预测更新、损益推演与预算差异分析的全链路，编排原子Skill并交付可追溯的经营预测资产。 触发：构建经营预算模型、年度预算与滚动预测工作流、预算专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170471204"
  s2: "年度预算与滚动预测工作流"
  s3: "构建经营预算模型"
  experts: ["AGT-041"]
  source: xpert-answer-pack
---
# 构建经营预算模型

> 二级工作流「年度预算与滚动预测工作流」· 三级任务「构建经营预算模型」· tid `7709037488170471204` · 隶属专家 AGT-041 · 状态 ready

## 技能说明

年度预算与滚动预测工作流是「财务管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖年度预算编制、分渠道收入预测、滚动预测更新、损益推演与预算差异分析的全链路，编排原子Skill并交付可追溯的经营预测资产。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **渠道收入自下而上建模完整且口径正确** — 5渠道×12月=60行自下而上建模齐全：驱动GMV=流量UV×(1+流量增长率)×转化率×(1+转化率增长率)×客单价×(1+客单价增长率)×日历系数，叠加新品爬坡GMV；渠道自下而上合计正确
2. **平衡系数α计算与披露正确** — 逐渠道计算α=年度GMV目标÷自下而上合计，披露α、缺口率、缺口金额；综合α=1.060739；α∈(0.95,1.20)
3. **季度权重拆分正确** — 季度权重=归一化(2026年该渠道季度GMV占比×结构调整系数)，每渠道四权重合计=1；季度目标=年度目标×权重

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

- 本地安装：`cp -r xpert-skills/7709037488170471204 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170471204/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
