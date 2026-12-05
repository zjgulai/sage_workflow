---
name: xpert-7709037479512952618
description: "门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。 触发：监控门店商品可售率、门店日常经营工作流、门店运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479512952618"
  s2: "门店日常经营工作流"
  s3: "监控门店商品可售率"
  experts: ["AGT-025", "AGT-021"]
  source: xpert-answer-pack
---
# 监控门店商品可售率

> 二级工作流「门店日常经营工作流」· 三级任务「监控门店商品可售率」· tid `7709037479512952618` · 隶属专家 AGT-025, AGT-021 · 状态 ready

## 技能说明

门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **可售率口径计算完整正确** — 须按附件01口径逐条判定{TOTAL_PAIRS}条在架记录：应在架=在售SKU∩适用范围覆盖单元，已下架SKU不参与；可售率=可售÷应在架，全渠道可售率{pct6(rate_all)}、断货率{pct6(oos_all)}
2. **可售SKU判定与状态过滤正确** — 上架状态∈{{在售,缺货下架,预售中}}与期末库存联合判定：在售∧库存≥1=可售，在售∧库存=0=隐性断货，缺货下架=显性断货，预售中单列
3. **断货SKU识别与断货率统计正确** — {len(EVENTS)}条断货事件须与在架断货标记一一对应；断货SKU={OOS_SKU_COUNT}个（{sku_ids_text(lambda m:m['oos']>0)}），断货率=断货门店数÷适用门店数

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

- 本地安装：`cp -r xpert-skills/7709037479512952618 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479512952618/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
