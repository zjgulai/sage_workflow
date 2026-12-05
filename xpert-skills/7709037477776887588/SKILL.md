---
name: xpert-7709037477776887588
description: "商品下架与召回协同工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品下架与召回从事件触发、双线分流、范围识别、渠道协同到执行闭环的全链路质量门禁。 触发：提交商品下架审批、商品下架与召回协同工作流、商品安全专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477776887588"
  s2: "商品下架与召回协同工作流"
  s3: "提交商品下架审批"
  experts: ["AGT-020", "AGT-017"]
  source: xpert-answer-pack
---
# 提交商品下架审批

> 二级工作流「商品下架与召回协同工作流」· 三级任务「提交商品下架审批」· tid `7709037477776887588` · 隶属专家 AGT-020, AGT-017 · 状态 ready

## 技能说明

商品下架与召回协同工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品下架与召回从事件触发、双线分流、范围识别、渠道协同到执行闭环的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **受影响批次识别正确** — 正确识别4个受影响批次：PB-20250820-N1/PB-20250910-N1/PB-20250922-N2/PB-20251015-N2（均领用不合格原料批次SIL-2516），依据ERP领料映射而非生产日期推断；并正确排除PB-20…
2. **暴露量三态核算正确** — 输出在库2,450件（杭州保税770/东莞保税380/京东仓200/FBA美西680/FBA欧洲420）、在途650件（FBA美西330/FBA欧洲200/京东干线120）、已售7,700件（分渠道七项2,300/1,700/800/1,4…
3. **紧急程度判定正确** — 判定P0-特急并逐项给出要素：一级安全缺陷（亚硝胺迁移0.021mg/kg超GB 28482限值0.01mg/kg达2.1倍，摄入型化学风险）+监管责令且有48h/72h法定时限+暴露10,800件+双法域；三级审批总时限≤16h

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

- 本地安装：`cp -r xpert-skills/7709037477776887588 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477776887588/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
