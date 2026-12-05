---
name: xpert-7709037531723435830
description: " 触发：归集客户反馈数据、客户体验洞察工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723435830"
  s2: "客户体验洞察工作流"
  s3: "归集客户反馈数据"
  experts: ["AGT-038"]
  source: xpert-answer-pack
---
# 归集客户反馈数据

> 二级工作流「客户体验洞察工作流」· 三级任务「归集客户反馈数据」· tid `7709037531723435830` · 隶属专家 AGT-038 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **归集口径与规则引用正确** — 正确引用附件05 R-01~R-08：归集窗口=2026-01-01~2026-03-31（含首尾，以反馈发生时间为准）；跨渠道去重五要件（非匿名客户标识+同SKU+同问题编码预判+时间差≤7天+不同渠道且双方在窗口内）；主渠道优先级客服工…
2. **S0原始记录分渠道统计准确** — 五渠道原始记录合计848条：客服工单207、商品评论310、NPS/CSAT调研173、社媒/论坛108、门店POS/店长反馈50；漏斗S0行与各附件明细行数勾稽一致
3. **跨渠道去重判定正确** — 识别12组同人同事件合并（27条成员记录→12条归集记录，剔除非主渠道成员15条）：3渠道组D01/D02/D11，2渠道组D03/D04/D05/D06/D07/D08/D09/D10/D12；去重要件=非匿名客户标识+同SKU+同问题编…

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

- 本地安装：`cp -r xpert-skills/7709037531723435830 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723435830/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
