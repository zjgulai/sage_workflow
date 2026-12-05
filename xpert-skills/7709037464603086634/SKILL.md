---
name: xpert-7709037464603086634
description: " 触发：评估商品安全风险、商品安全事件与召回工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464603086634"
  s2: "商品安全事件与召回工作流"
  s3: "评估商品安全风险"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 评估商品安全风险

> 二级工作流「商品安全事件与召回工作流」· 三级任务「评估商品安全风险」· tid `7709037464603086634` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **GB 31701合规口径与限量正确** — 明确12批均按36个月及以下婴幼儿纺织产品A类；甲醛≤20 mg/kg；可分解致癌芳香胺染料禁用且清单胺限量值≤20 mg/kg；强制合规门槛优先于暴露量化
2. **超标批与预警批识别完整** — 甲醛超标3批=CL01-2512B(31.8)、CL01-2512C(28.6)、SL04-2512I(42.5)；联苯胺超标3批=CS02-2512E(26.4)、CS02-2512F(23.8)、SV03-2512H(31.2)；预警合…
3. **暴露量化公式与参数使用正确** — 写出并执行D=C×[A×G/10^7]×k×T；ER=D/Dref；四个SKU接触质量为0.01764/0.01224/0.00840/0.01634kg，穿着时长10/8/9/10h/day，Dref甲醛0.01152、偶氮0.00230…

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

- 本地安装：`cp -r xpert-skills/7709037464603086634 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464603086634/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
