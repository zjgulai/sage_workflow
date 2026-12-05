---
name: xpert-7709037536353898283
description: " 触发：评估区域供给覆盖、本地供给运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536353898283"
  s2: "本地供给运营工作流"
  s3: "评估区域供给覆盖"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 评估区域供给覆盖

> 二级工作流「本地供给运营工作流」· 三级任务「评估区域供给覆盖」· tid `7709037536353898283` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围与双维口径正确** — 覆盖全部12个商圈（武林/湖滨/钱江新城/滨江星光大道/城西银泰/拱墅万达/未来科技城/萧山万象汇/下沙大学城/临平新城/良渚文化村/富阳银泰）；SKU覆盖率=商圈联合在架SKU/200（去重口径）；时段覆盖率=Σ达标时段需求权重15/20…
2. **SKU覆盖率测算正确** — 12商圈在架合计与覆盖率正确：武林182=91.0%/湖滨186=93.0%/钱江170=85.0%/滨江160=80.0%/拱墅155=77.5%/城西150=75.0%/萧山145=72.5%/未来140=70.0%/下沙128=64.…
3. **时段加权覆盖率测算正确** — 12商圈时段覆盖率正确：武林100/湖滨100/钱江95/城西95/拱墅80/萧山80/临平80/富阳80/滨江75/未来75/下沙75/良渚40%；判定逐格与附件04一致（如良渚仅下午+晚高峰达标，缺早/午/夜/深4时段）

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

- 本地安装：`cp -r xpert-skills/7709037536353898283 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536353898283/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
