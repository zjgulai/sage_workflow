---
name: xpert-7709037488170077988
description: " 触发：编制零售数据目录、零售数据治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170077988"
  s2: "零售数据治理工作流"
  s3: "编制零售数据目录"
  experts: ["AGT-045", "AGT-046"]
  source: xpert-answer-pack
---
# 编制零售数据目录

> 二级工作流「零售数据治理工作流」· 三级任务「编制零售数据目录」· tid `7709037488170077988` · 隶属专家 AGT-045, AGT-046 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **语义层范围与物理表级目录区隔正确** — 明确本题只编制指标语义层目录，对象包括指标名称、业务定义、公式、时间口径、维度、过滤条件、别名、负责人、版本、状态和下游使用；明确排除物理表、字段、库表owner、密级、存储位置和系统实例
2. **正式目录规模与原子/派生分类正确** — 正式目录共26个指标：原子12个（AT001~AT012）、派生14个（D001~D014）；已发布25个、评审中1个；比率类指标均归为派生指标
3. **核心零售指标定义正确** — GMV=有效零售订单支付金额合计且不扣退款退货、不含未支付；营业收入=GMV-退款金额；毛利额=营业收入-销售成本；毛利率=毛利额/营业收入；复购率=滚动365天复购买家数/支付买家数；退货率=退货商品金额/GMV；客单价=GMV/支付订单…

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

- 本地安装：`cp -r xpert-skills/7709037488170077988 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170077988/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
