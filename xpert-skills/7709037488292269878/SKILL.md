---
name: xpert-7709037488292269878
description: " 触发：配置门店商品范围、门店开业筹备工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488292269878"
  s2: "门店开业筹备工作流"
  s3: "配置门店商品范围"
  experts: ["AGT-025", "AGT-024"]
  source: xpert-answer-pack
---
# 配置门店商品范围

> 二级工作流「门店开业筹备工作流」· 三级任务「配置门店商品范围」· tid `7709037488292269878` · 隶属专家 AGT-025, AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **候选池范围与SKU索引完整性** — 正确识别2026-05社区精选店开业共360个候选SKU，覆盖8个类目（纸尿裤湿巾/奶粉辅食/洗护清洁/服饰鞋帽/寝居用品/玩具益智/出行用品/喂养器具），逐条使用SKU编号、类目、品名、包装类型、小包装替代标记、成本价、零售价建立索引，无…
2. **周转动销双维筛选与恰压线分级** — 正确识别周转等级：≤30天高周转、31-45天达标周转（含45恰压线上限）、46-60天观察周转（含60恰压线上限）、>60天低周转；动销等级：≥70%高动销、60-69%达标动销、50-59%观察动销（含50恰压线下限）、<50%低动销；…
3. **包装适配与小包装替代判定** — 正确识别包装适配：小包装/试用装适配优先（4分）、标准装零售≤200元适配标准（3分）、标准装零售>200元偏大关注（2分）、大包装以小包装替代（2分）或不适配（1分）；大包装一律不直接入选；输出零售200元恰压线与大小包装判例。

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

- 本地安装：`cp -r xpert-skills/7709037488292269878 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488292269878/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
