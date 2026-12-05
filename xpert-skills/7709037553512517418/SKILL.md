---
name: xpert-7709037553512517418
description: " 触发：优化商品搜索标题、搜索与站内流量运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037553512517418"
  s2: "搜索与站内流量运营工作流"
  s3: "优化商品搜索标题"
  experts: ["AGT-022", "AGT-032"]
  source: xpert-answer-pack
---
# 优化商品搜索标题

> 二级工作流「搜索与站内流量运营工作流」· 三级任务「优化商品搜索标题」· tid `7709037553512517418` · 隶属专家 AGT-022, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SKU池与目标词索引完整性** — 正确识别96个在售SKU、8个品类、64个唯一目标词；每SKU指派5个目标词、映射行480行闭合；逐条使用SKU编码、品类、商品名、当前标题、目标词、30日搜索量与证据位置建立索引，无遗漏、无重复、无串项。
2. **判定口径执行与恰压线识别** — 正确执行：字符≤60（恰60达标、恰61超限）、核心词位置≤15前置（恰15前置、恰16未前置）、品牌词「棉朵BloomBaby」唯一写法、敏感13词/违禁14词/合规5词词典命中、覆盖命中数分档（≤2/≤4/全覆盖）、合规≥2。
3. **P0-P3优先级分级判定** — 正确按P0（违禁/超限/核心未命中）>P1（敏感/品牌缺失或变体/核心未前置/覆盖≤2）>P2（覆盖≤4或字符<30或合规<2）>P3顺序判定，分布P0=12、P1=34、P2=24、P3=26，合计96。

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

- 本地安装：`cp -r xpert-skills/7709037553512517418 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037553512517418/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
