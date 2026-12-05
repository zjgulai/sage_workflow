---
name: xpert-7709037476783361828
description: "平台活动运营工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖电商平台大促活动的报名资格筛选、资源排期、折扣管理、库存匹配与经营复盘的全生命周期管理，交付「可审计的平台活动报名名单与经营结论」。 触发：筛选活动报名商品、平台活动运营工作流、平台活动运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476783361828"
  s2: "平台活动运营工作流"
  s3: "筛选活动报名商品"
  experts: ["AGT-026", "AGT-032"]
  source: xpert-answer-pack
---
# 筛选活动报名商品

> 二级工作流「平台活动运营工作流」· 三级任务「筛选活动报名商品」· tid `7709037476783361828` · 隶属专家 AGT-026, AGT-032 · 状态 ready

## 技能说明

平台活动运营工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖电商平台大促活动的报名资格筛选、资源排期、折扣管理、库存匹配与经营复盘的全生命周期管理，交付「可审计的平台活动报名名单与经营结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **判定单元拆分与口径建立完整且正确** — 72个候选SKU须按各自在售渠道计划拆分为SKU×渠道判定单元（共129个），判定粒度为单元而非SKU；日均销量=近30天销量÷30、库存覆盖天数=库存量÷日均销量、活动毛利率=（活动价-单位成本）÷活动价、预计活动销售额=活动价×日均销量…
2. **R1~R5硬门槛规则执行正确** — R1平台资格（资质有效且直播间已报备）、R2禁用商品、R3价格门槛（活动价<日常价且≥平台最低价）、R4库存覆盖≥7天、R5活动毛利率≥类目底线逐单元判定；R1未命中15个、R2未命中9个、R3未命中11个、R4未命中15个、R5未命中9个…
3. **R6质量风险软门槛与备选机制正确** — R1~R5全命中但退货率>类目上限或投诉数>类目上限的单元判备选而非拒绝；R6未命中单元数=11，其中质量风险备选7个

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

- 本地安装：`cp -r xpert-skills/7709037476783361828 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476783361828/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
