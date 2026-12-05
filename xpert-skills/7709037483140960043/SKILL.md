---
name: xpert-7709037483140960043
description: " 触发：测算本地补贴成本、本地补贴与活动工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483140960043"
  s2: "本地补贴与活动工作流"
  s3: "测算本地补贴成本"
  experts: ["AGT-026", "AGT-035"]
  source: xpert-answer-pack
---
# 测算本地补贴成本

> 二级工作流「本地补贴与活动工作流」· 三级任务「测算本地补贴成本」· tid `7709037483140960043` · 隶属专家 AGT-026, AGT-035 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **统一汇率口径与预算沉淀释放核算正确** — 严格使用固定汇率CNY=1.00、USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41统一折算CNY；准确算出预算发放总面额3,458,870.00元、实际已核销1,830,222.00元（金额核销率52.91%/件…
2. **显性补贴分摊与核销/坑位费复算准确** — 准确按平台协议出资比例拆分净成交平台出资414,475.94元与品牌有效显性补贴1,282,774.06元；准确加计Amazon US核销费18,207.24元、Amazon DE核销费5,183.10元（共23,390.34元）及CMP-…
3. **隐性履约成本拆分准确（不可逆券损与逆向物流）** — 准确区分退货冲正收回34,186.51元（不计成本）与退货不可逆券损65,934.55元（国内10,074.19/跨境55,860.36）；准确核算逆向物流与拆封报废折损127,977.56元（国内48,064.58/跨境79,912.98…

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

- 本地安装：`cp -r xpert-skills/7709037483140960043 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483140960043/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
