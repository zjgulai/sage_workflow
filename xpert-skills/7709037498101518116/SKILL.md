---
name: xpert-7709037498101518116
description: " 触发：评估库存分配优先级、库存分配与调拨工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498101518116"
  s2: "库存分配与调拨工作流"
  s3: "评估库存分配优先级"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 评估库存分配优先级

> 二级工作流「库存分配与调拨工作流」· 三级任务「评估库存分配优先级」· tid `7709037498101518116` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **大促场景区隔与口径建立** — 明确本题为618/双11类大促峰值保障分配，评估对象为8个渠道/仓组×6品类×48行，不按日常销量周期做常规分配；正确使用决策时点、峰值窗口、中央柔性池和渠道/仓组分配单元口径。
2. **峰值需求与库存缺口逐行实算** — 按日常均销×峰值天数×峰值系数计算峰值需求并ROUND_HALF_UP到整数；当前保障=锁定库存+截仓前在途；初始缺口=MAX(需求-保障,0)；48行全部复算。
3. **物流截仓时效与紧迫度分档** — 以决策时点2026-05-20 10:00计算截仓缓冲小时，并按≤24/≤48/≤72/≤96/>96小时映射1.000000/0.800000/0.600000/0.400000/0.200000；正确处理恰压线。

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

- 本地安装：`cp -r xpert-skills/7709037498101518116 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498101518116/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
