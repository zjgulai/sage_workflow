---
name: xpert-7709037520256995108
description: "零售定价管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖竞争商品价格采集、价格带比对、市场定位判定与定价策略输入的全链路管理。 触发：采集竞争商品价格、零售定价管理工作流、定价分析专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520256995108"
  s2: "零售定价管理工作流"
  s3: "采集竞争商品价格"
  experts: ["AGT-026"]
  source: xpert-answer-pack
---
# 采集竞争商品价格

> 二级工作流「零售定价管理工作流」· 三级任务「采集竞争商品价格」· tid `7709037520256995108` · 隶属专家 AGT-026 · 状态 ready

## 技能说明

零售定价管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖竞争商品价格采集、价格带比对、市场定位判定与定价策略输入的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **竞品价格采集整理完整正确** — 报价整理必须覆盖3类目×3SKU×5渠道形成的45条当前报价及4条同键旧报价，共49条；整理键=SKU ID+渠道+卖家类型；同键只保留最高采集序号
2. **币种折算与税费口径统一正确** — 每笔报价按人民币基数、税费、服务费、统一到手价四步计算；有效报价合计基数6,860.76元、税费403.78元、服务费115.64元、到手价7,380.18元，勾稽差0.00元
3. **价格带统计与中位数计算正确** — 三类目有效报价与中位数必须为：进口奶粉有效13条，中位数40.472222元/100g，四带1/5/4/3；进口纸尿裤有效12条，中位数2.796936元/片，四带1/3/5/3；进口洗护有效12条，中位数38.225000元/100ml，…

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

- 本地安装：`cp -r xpert-skills/7709037520256995108 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520256995108/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
