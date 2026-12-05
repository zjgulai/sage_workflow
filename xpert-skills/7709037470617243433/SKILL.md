---
name: xpert-7709037470617243433
description: " 触发：评估舆情影响等级、舆情与危机沟通工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470617243433"
  s2: "舆情与危机沟通工作流"
  s3: "评估舆情影响等级"
  experts: ["AGT-029", "AGT-043"]
  source: xpert-answer-pack
---
# 评估舆情影响等级

> 二级工作流「舆情与危机沟通工作流」· 三级任务「评估舆情影响等级」· tid `7709037470617243433` · 隶属专家 AGT-029, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **数据清洗与物理案件去重准确** — 按CR-01剔除2条社媒转发(SOC-22/23)与2条非折叠误标(SOC-20/21)，得BB-1000有效声量18条(突增9.00x)、有效1星夹手差评8条(1.82%)；按附件02归并池去重得唯一物理实锤16件(US 11+EU/UK…
2. **五维评分与硬规则一票升级正确** — BB-1000五维得分准确：D1=21(8+6+7)、D2=14(8+6)、D3=20(9+6+5)、D4=17(9+8)、D5=6(S2敞口)，总分78分初判II级(重大危机)；识别HR-03未触发(NCX最高4.60%<5%)，但命中H…
3. **同系SKU及配件风险隔离正确** — 明确BB-1100使用独立模具MOLD-HJ-11A，有效声量仅1条(1.17x)、0实锤、召回概率0.0%、总分4分评为IV级(一般关注)，不纳入召回或停售；BB-Rain雨罩无缺陷，仅单列$773.58连带减销损益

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

- 本地安装：`cp -r xpert-skills/7709037470617243433 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470617243433/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
