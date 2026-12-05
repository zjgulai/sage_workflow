---
name: xpert-7709037487876837183
description: "商家清退工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核验、未结订单识别、待结款项测算与清退执行的全链路质量门禁。 触发：识别商家未结订单、商家清退工作流、平台清退专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487876837183"
  s2: "商家清退工作流"
  s3: "识别商家未结订单"
  experts: ["AGT-024", "AGT-027"]
  source: xpert-answer-pack
---
# 识别商家未结订单

> 二级工作流「商家清退工作流」· 三级任务「识别商家未结订单」· tid `7709037487876837183` · 隶属专家 AGT-024, AGT-027 · 状态 ready

## 技能说明

商家清退工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核验、未结订单识别、待结款项测算与清退执行的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **全量订单逐笔覆盖正确** — 必须逐笔核对32笔订单，覆盖6个商家；订单数、分类合计、商家合计均为32，不得抽样或漏数
2. **分类优先级与最终分类正确** — 分类必须为在途5、售后4、账期未到5、账期已到未结3、退款未闭环2、风控冻结2、已结清10、取消无义务1；优先级不得颠倒
3. **在途边界识别正确** — 在途未完结必须为5笔：ORD-26002、ORD-26009、ORD-26015、ORD-26022、ORD-26030；ORD-26022已签收但自动确认截止日2026-11-23晚于扫描日，仍判在途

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

- 本地安装：`cp -r xpert-skills/7709037487876837183 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487876837183/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
