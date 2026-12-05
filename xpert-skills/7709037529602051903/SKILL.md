---
name: xpert-7709037529602051903
description: " 触发：匹配退换货处理规则、退换货与退款工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529602051903"
  s2: "退换货与退款工作流"
  s3: "匹配退换货处理规则"
  experts: ["AGT-037", "AGT-020"]
  source: xpert-answer-pack
---
# 匹配退换货处理规则

> 二级工作流「退换货与退款工作流」· 三级任务「匹配退换货处理规则」· tid `7709037529602051903` · 隶属专家 AGT-037, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **退换货规则库建立与条款结构化** — 依据附件02的C01~C12政策条款编制结构化规则库：以品类、退货原因、时效天数（申请日期-签收日期自然日）、历史售后次数（近12个月累计、不含本单）为条件维度，输出处理路径（退货退款/换货/维修/拒绝受理）与退款比例，含兜底默认规则R12…
2. **退换货申请单明细完整性与字段口径** — 对附件03的120条退换货申请单逐条建立索引：申请单号、订单号、申请日期、签收日期、品类、SKU、数量、单价、商品金额、申请退款金额、客户编号、历史售后次数、退货原因、渠道、凭证状态、备注，无遗漏、无重复、无串项；时效天数=申请日期-签收日…
3. **规则命中匹配执行与优先级消解** — 按规则优先级升序对每条申请单做首条命中匹配：R01历史≥3次一律拒绝→R02出行装备质量30天内维修→R03玩具质量15天内维修→R04消耗品主观退货拒绝→R05临期过期拒绝→R06非质量超时效拒绝→R07质量超时效拒绝→R08尺码不合7天…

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

- 本地安装：`cp -r xpert-skills/7709037529602051903 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529602051903/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
