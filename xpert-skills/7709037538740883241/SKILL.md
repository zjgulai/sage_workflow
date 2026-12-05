---
name: xpert-7709037538740883241
description: "门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。 触发：识别门店经营异常、门店日常经营工作流、门店运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538740883241"
  s2: "门店日常经营工作流"
  s3: "识别门店经营异常"
  experts: ["AGT-025", "AGT-021"]
  source: xpert-answer-pack
---
# 识别门店经营异常

> 二级工作流「门店日常经营工作流」· 三级任务「识别门店经营异常」· tid `7709037538740883241` · 隶属专家 AGT-025, AGT-021 · 状态 ready

## 技能说明

门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **指标复算口径正确** — 12店均须复算客流/订单/销售额/客单价/转化率/人效/坪效；日均=合计÷20、坪效分母=可售面积×实际营业天数、人效分母=排班人时合计
2. **双基线与节假日阈值运用正确** — 促销基线（去年618同期）用于R1/R3/R4/R5，日常基线（5月30日均）用于R2取低与R6日级参照；端午日6/19-6/20的R6阈值放宽至0.40
3. **异常规则触发判定完整** — 12店×6规则=72项判定，触发13次：R1=2、R2=1、R3=3、R4=4、R5=1、R6=2；逐店明细可溯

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

- 本地安装：`cp -r xpert-skills/7709037538740883241 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538740883241/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
