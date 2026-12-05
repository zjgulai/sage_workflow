---
name: xpert-7709037509585456938
description: "零售产品需求与发布工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务需求收集与分析、产品需求说明（PRD）编写、开发排期与资源评估、验收标准定义、发布上线与复盘的全链路质量门禁。 触发：分析零售业务需求、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509585456938"
  s2: "零售产品需求与发布工作流"
  s3: "分析零售业务需求"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 分析零售业务需求

> 二级工作流「零售产品需求与发布工作流」· 三级任务「分析零售业务需求」· tid `7709037509585456938` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务需求收集与分析、产品需求说明（PRD）编写、开发排期与资源评估、验收标准定义、发布上线与复盘的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评分模型执行正确** — 按R1~R5对7个非范围外候选逐项计算S1~S4与综合分：S1=覆盖工单量/50,350×100（不封顶）、S2=min(痛点严重度合计/25,1)×100、S3=可行档位（高100/中高80/中60/低30）、S4=ROI档位（≥1.5→…
2. **覆盖量汇总正确** — 按附件03关联意图将附件01工单量求和：DR-01=44,900（I01~I16，样本≥500）、DR-02/DR-03=50,350（全部）、DR-04=6,400（I07+I13+I15+I20）、DR-05=27,900（外语占比≥8…
3. **范围外排除正确** — DR-08坐席绩效看板改造判定范围外（属客服系统既有迭代CS-3.5排期），按R6不进入评分、不占优先级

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

- 本地安装：`cp -r xpert-skills/7709037509585456938 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509585456938/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
