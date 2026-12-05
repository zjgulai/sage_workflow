---
name: xpert-7709037483141664555
description: " 触发：制定采购谈判策略、采购谈判与合同工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141664555"
  s2: "采购谈判与合同工作流"
  s3: "制定采购谈判策略"
  experts: ["AGT-015", "AGT-043"]
  source: xpert-answer-pack
---
# 制定采购谈判策略

> 二级工作流「采购谈判与合同工作流」· 三级任务「制定采购谈判策略」· tid `7709037483141664555` · 隶属专家 AGT-015, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **国内CNY业务口径与基础规则锁定** — 严格限定2026国内包材与天然原料CNY含13%增值税到杭州仓口径；正确引用NEG-01配额上限(主供≤70%/已认证新准入≤30%)、NEG-03月结45天基准与4.8%年化资金率、NEG-04 8.0%年化库存持有费率
2. **2025基准与2026预算目标核算准确** — 准确核算三大品类需求量、2025基准采购额与2026预算上限：MAT-SIL 180万套(756.00万→714.42万，-5.5%)、MAT-COT 160吨(680.00万→652.80万，-4.0%)、MAT-PKG 95万套(1,1…
3. **9家供应商Should-Cost与卖方底线核验** — 准确复算9家供应商Should-Cost及卖方保底价(成本×1.04)：S01(3.68→3.83)/S02(3.60→3.74)/S03(3.55→3.69)、C01(37800→39312)/C02(37500→39000)/C03(3…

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

- 本地安装：`cp -r xpert-skills/7709037483141664555 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141664555/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
