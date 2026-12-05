---
name: xpert-7709037446717542180
description: " 触发：分析客户采购需求、关键客户销售工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717542180"
  s2: "关键客户销售工作流"
  s3: "分析客户采购需求"
  experts: ["AGT-025", "AGT-036"]
  source: xpert-answer-pack
---
# 分析客户采购需求

> 二级工作流「关键客户销售工作流」· 三级任务「分析客户采购需求」· tid `7709037446717542180` · 隶属专家 AGT-025, AGT-036 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **潜在大客户批次索引完整性** — 正确识别首批30家潜在大客户，逐家使用客户编号、名称、区域、业态、门店数、主营类目、数据来源、履约及时率、退货率、信用评级、合作意向、数据起始月建立索引，无遗漏、无重复、无串项。
2. **历史订单画像统计准确性** — 正确计算每家客户12个月窗口内的总采购件数、总采购金额、总订单次数、数据月数、月均件数、客户综合单价，并输出近3月/前3月件数合计与近3月/前3月有效月数。
3. **需求预测口径执行** — 正确按附件03口径计算2026-07预测：基准月均=近3月合计÷近3月有效月数；趋势系数=MIN(1.15,MAX(0.85,原始环比))；季节系数按主营类目查表；预测件数=ROUND(基准×趋势×季节,0)；预测金额=ROUND(件数×综…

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

- 本地安装：`cp -r xpert-skills/7709037446717542180 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717542180/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
