---
name: xpert-7709037491399593782
description: "零售定价管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖竞争商品价格采集、价格带比对、市场定位判定与定价策略输入的全链路管理。 触发：采集竞争商品价格、零售定价管理工作流、定价分析专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399593782"
  s2: "零售定价管理工作流"
  s3: "采集竞争商品价格"
  experts: ["AGT-026"]
  source: xpert-answer-pack
---
# 采集竞争商品价格

> 二级工作流「零售定价管理工作流」· 三级任务「采集竞争商品价格」· tid `7709037491399593782` · 隶属专家 AGT-026 · 状态 ready

## 技能说明

零售定价管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖竞争商品价格采集、价格带比对、市场定位判定与定价策略输入的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **采集范围与原始记录整理完整** — 覆盖天猫、京东、抖音3个国内平台、4个品类、16个竞品；原始记录160条全部入底稿；记录ID、平台、店铺、日期、同键序号、币种、规格与金额字段完整
2. **币种折算与金额口径统一正确** — 先按同币种计算实付原币=标价-平台券-店铺券+运费，再按附件04汇率折算CNY并ROUND_HALF_UP保留2位；非CNY有效记录6条全部折算
3. **规格与标准单位口径统一正确** — 奶粉元/100g、纸尿裤元/片、洗护元/100ml、服饰元/件；标准单价=实付CNY/标准规格数×单位缩放；规格不一致记录不得进入有效样本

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

- 本地安装：`cp -r xpert-skills/7709037491399593782 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399593782/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
