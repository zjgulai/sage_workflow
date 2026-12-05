---
name: xpert-7709037506007699236
description: " 触发：跟踪缺货恢复进度、商品可售率管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506007699236"
  s2: "商品可售率管理工作流"
  s3: "跟踪缺货恢复进度"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 跟踪缺货恢复进度

> 二级工作流「商品可售率管理工作流」· 三级任务「跟踪缺货恢复进度」· tid `7709037506007699236` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **缺货恢复跟踪范围与台账完整性** — 正确识别本跟踪期18个缺货SKU、4个渠道、3个履约仓形成的72个渠道库存池与18张补货采购单，逐条使用SKU编码、渠道、仓库、PO单号、日均需求、分配补货量、可售恢复日、同步状态、缺货开始日、缺货原因建立索引，无遗漏、无重复、无串项。
2. **恢复链路节点与日期口径执行** — 正确按五节点链路核验：采购确认→供应商发货→到仓收货→质检上架→渠道同步；计划可售恢复日=预计到货日+4天；质检上架日=实际到货日+ROUNDUP(质检时长/24,0)；缺货天数按已同步池取可售恢复日、未恢复池取基准日2026-10-31的…
3. **SKU×渠道×仓库恢复达成率测算** — 按渠道池逐池计算销售缺口G=日均需求×缺货天数、已恢复量R=已同步池MIN(分配补货量,G)/未恢复池=0、恢复达成率=ΣR÷ΣG保留6位小数；再按SKU、渠道、仓库、全盘四层SUMIFS汇总，分层合计与明细层一致。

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

- 本地安装：`cp -r xpert-skills/7709037506007699236 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506007699236/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
