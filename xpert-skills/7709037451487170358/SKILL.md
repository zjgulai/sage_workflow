---
name: xpert-7709037451487170358
description: "销售订单与回款工作流是“销售与订单履约”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户下单或渠道订单触发”启动，编排原子Skill并交付“形成可审计的订单草稿与回款计划”。 触发：创建销售订单草稿、销售订单与回款工作流、订单专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451487170358"
  s2: "销售订单与回款工作流"
  s3: "创建销售订单草稿"
  experts: ["AGT-025", "AGT-040"]
  source: xpert-answer-pack
---
# 创建销售订单草稿

> 二级工作流「销售订单与回款工作流」· 三级任务「创建销售订单草稿」· tid `7709037451487170358` · 隶属专家 AGT-025, AGT-040 · 状态 ready

## 技能说明

销售订单与回款工作流是“销售与订单履约”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户下单或渠道订单触发”启动，编排原子Skill并交付“形成可审计的订单草稿与回款计划”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **有效行筛选正确** — 申请单14行中仅10行进入草稿：FF-BANANA×80剔除（MD-RP-2025Q3有售但Q4价目表已下架调出）、TY-TEETHER×50剔除（同上）、FF-OAT×25剔除（25<MOQ30）、CL-BODY×280剔除（可用库存25…
2. **价目版本匹配与单价正确** — 10个有效行单价一律取MD-RP-2025Q4生效含税价：NB-DB01 58.00、NB-DB02 66.00、NB-Pull 72.00、MF-900 168.00、MF-800 152.00、FF-RICE 46.00、CL-WIPE…
3. **折前货值与明细金额正确** — 10行金额=数量×Q4含税单价：NB-DB01 300×58.00=17,400.00、NB-DB02 200×66.00=13,200.00、NB-Pull 60×72.00=4,320.00、MF-900 60×168.00=10,08…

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

- 本地安装：`cp -r xpert-skills/7709037451487170358 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451487170358/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
