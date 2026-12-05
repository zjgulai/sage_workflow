---
name: xpert-7709037494034403108
description: " 触发：制定采购谈判策略、采购谈判与合同工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494034403108"
  s2: "采购谈判与合同工作流"
  s3: "制定采购谈判策略"
  experts: ["AGT-015", "AGT-043"]
  source: xpert-answer-pack
---
# 制定采购谈判策略

> 二级工作流「采购谈判与合同工作流」· 三级任务「制定采购谈判策略」· tid `7709037494034403108` · 隶属专家 AGT-015, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **NEG口径基准与总盘规模复算准确** — 正确引用USD主口径与USD/CNY=7.10汇率对照、年化资金成本率6.0%；正确复算4款SKU年需求总量86,000台、2025基准采购额$1,329,600.00（CNY 9,440,160.00）、原厂2026报价额$1,476,9…
2. **BOM成本核验与超期模具摊销剥离准确** — 按附件02工程核验明细正确剥离虚报水分并计算公允目标底价：FM-02=$24.72（+$0.72）、BM-500=$39.52（+$1.52）、PT-03=$8.61（+$0.21）、TP-02=$6.94（先剥离超期$0.40摊销至$6.…
3. **双源切换总成本与1年/2年BATNA分型正确** — 正确复算一次性切换成本与爬坡欠产中断损失合计：FM-02=$72,000（$54k+$18k）、BM-500=$132,000（$96k+$36k）、PT-03=$38,400（$32k+$6.4k）、TP-02=$48,000（$40.8…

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

- 本地安装：`cp -r xpert-skills/7709037494034403108 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494034403108/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
