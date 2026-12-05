---
name: xpert-7709037520257306404
description: "零售产品需求与发布工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务需求收集与分析、产品需求说明（PRD）编写、开发排期与资源评估、验收标准定义、发布上线与复盘的全链路质量门禁。 触发：分析零售业务需求、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520257306404"
  s2: "零售产品需求与发布工作流"
  s3: "分析零售业务需求"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 分析零售业务需求

> 二级工作流「零售产品需求与发布工作流」· 三级任务「分析零售业务需求」· tid `7709037520257306404` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务需求收集与分析、产品需求说明（PRD）编写、开发排期与资源评估、验收标准定义、发布上线与复盘的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评分模型执行正确** — 按R1~R5对7个非存量功能包逐项计算S1~S4与综合分：S1=min(诉求量/700,1)×100、S2=min(年化收益/60万元,1)×100、S3=(6-替代度指数)/5×100、S4人日档位、综合分=0.30/0.25/0.25/…
2. **诉求量汇总正确** — 按附件04关联主题将附件01工单+访谈提及求和：FG-01=826、FG-02=516、FG-03=539、FG-04=448、FG-05=233、FG-06=191、FG-07=163、FG-08=160
3. **存量覆盖排除正确** — FG-08陈列巡店上报判定存量覆盖（巡店宝SaaS已覆盖、附件03替代度5），按R6不进入评分、不占名额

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

- 本地安装：`cp -r xpert-skills/7709037520257306404 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520257306404/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
