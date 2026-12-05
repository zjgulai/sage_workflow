---
name: xpert-7709037473921797951
description: " 触发：更新商品可售状态、商品可售率管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473921797951"
  s2: "商品可售率管理工作流"
  s3: "更新商品可售状态"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 更新商品可售状态

> 二级工作流「商品可售率管理工作流」· 三级任务「更新商品可售状态」· tid `7709037473921797951` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **可售状态判定范围与对象完整性** — 正确识别36个SKU×5个渠道共180个可售状态单元格、6态状态分类、昨日快照基准2026-10-14与日更批次2026-10-15口径，逐格建立索引，无遗漏、无重复、无串项。
2. **可售状态判定规则与优先级** — 正确执行人工冻结>区域限售>库存口径的判定优先级；电商共享池按MIN(池净可售,渠道配额)-渠道锁定库存计算现货可售库存，美团闪购仅用门店自提池且不支持预售；现货可售库存>安全库存判现货可售，0<现货可售库存≤安全库存判低库存警戒，现货可售…
3. **SKU×渠道判定明细完整性** — 180行判定明细逐格给出渠道SKU键、渠道、SKU、品类、安全库存、预售参数、冻结/限售标记、池净可售、现货可售库存、有效预售量、今日状态、昨日状态、是否变更、卖力指数、变更方向与恰压线标记。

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

- 本地安装：`cp -r xpert-skills/7709037473921797951 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473921797951/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
