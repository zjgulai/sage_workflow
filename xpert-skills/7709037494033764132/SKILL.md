---
name: xpert-7709037494033764132
description: " 触发：归集可变经营成本、单位经济性分析工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494033764132"
  s2: "单位经济性分析工作流"
  s3: "归集可变经营成本"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 归集可变经营成本

> 二级工作流「单位经济性分析工作流」· 三级任务「归集可变经营成本」· tid `7709037494033764132` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多币种折算与净收/单均分母口径正确** — 正确引用CBV-01基准汇率（USD=7.10、EUR=7.80、GBP=9.15、MXN=0.41、CNY=1.00），统一以净销售件数34,630件（36,100-1,470）为单均分母，剔除DE 19%/UK 20%/MX 16%代扣…
2. **8类常规可变经营成本归集复算准确** — 全盘8类稳态可变成本总池合计¥6,196,651.09（¥178.94/单，89.92%）：①退税净COGS ¥1,944,808.00、②常规头程¥388,366.45、③关税清关¥466,925.46、④佣金结汇¥977,569.09、…
3. **销售代扣及进口可抵扣VAT/IVA严格剔除** — 显式识别并剔除两类流转税：销售端代扣VAT/IVA合计¥603,740.70（DE ¥249,865.20 / UK ¥235,795.50 / MX ¥118,080.00）不计入净营收或成本；进口环节可抵扣VAT/IVA合计¥215,8…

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

- 本地安装：`cp -r xpert-skills/7709037494033764132 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494033764132/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
