---
name: xpert-7709037541705617171
description: " 触发：匹配退货分流规则、退货逆向履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541705617171"
  s2: "退货逆向履约工作流"
  s3: "匹配退货分流规则"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 匹配退货分流规则

> 二级工作流「退货逆向履约工作流」· 三级任务「匹配退货分流规则」· tid `7709037541705617171` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **退货单索引与台账完整性** — 正确识别240笔退货单、8个品类、9个退货原因、A/B/C/D四级质检等级（含非法值'待检'），逐条使用退货单号、原订单号、日期、品类、原因、等级、数量、单价、金额、渠道、质检单号与证据位置建立索引，无遗漏、无重复、无串项。
2. **规则库建立与匹配键口径** — 正确建立43条规则的匹配键（品类|原因|等级，通配=全部品类/全部原因/全部等级）、T1-T7层级序与参数（折扣率/追回率/返修费），同层内匹配键唯一、层级仲裁口径正确。
3. **规则匹配执行与优先级仲裁** — 正确执行逐单规则匹配：命中227笔、未命中13笔；优先级仲裁判例正确——出行用品质量问题按T2全等级退供应商、纸尿裤质量问题C级按T1报废、纸尿裤/喂养/孕产临期按T1从严（A6折/B/C报废）。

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

- 本地安装：`cp -r xpert-skills/7709037541705617171 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541705617171/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
