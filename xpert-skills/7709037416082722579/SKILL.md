---
name: xpert-7709037416082722579
description: "直播场控运营工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次从商品链接配置、直播中实时监控（流量/转化/内容/异常）到场后复盘归档的全链路场控动作。 触发：监控直播商品转化、直播场控运营工作流、直播场控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037416082722579"
  s2: "直播场控运营工作流"
  s3: "监控直播商品转化"
  experts: ["AGT-033", "AGT-030"]
  source: xpert-answer-pack
---
# 监控直播商品转化

> 二级工作流「直播场控运营工作流」· 三级任务「监控直播商品转化」· tid `7709037416082722579` · 隶属专家 AGT-033, AGT-030 · 状态 ready

## 技能说明

直播场控运营工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次从商品链接配置、直播中实时监控（流量/转化/内容/异常）到场后复盘归档的全链路场控动作。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围完整性** — 以附件04 LC-001~009为唯一判定依据，对附件01的6场与附件02的36条商品记录全覆盖复算与判定，无遗漏、无新增场次或SKU
2. **GPM计算与平台×时段分档正确** — 按GPM=GMV÷UV×1000计算，并分别套用抖音早场750/晚场1000、天猫早场700/晚场900、快手午场650/晚场800目标
3. **商品指标分母口径正确** — CTR=点击÷曝光，商品转化率=订单数÷点击次数，退款率=退款金额÷GMV；百分比保留至少1位小数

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

- 本地安装：`cp -r xpert-skills/7709037416082722579 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037416082722579/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
