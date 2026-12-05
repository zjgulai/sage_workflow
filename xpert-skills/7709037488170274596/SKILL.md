---
name: xpert-7709037488170274596
description: " 触发：评估供应商财务风险、供应商准入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170274596"
  s2: "供应商准入工作流"
  s3: "评估供应商财务风险"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 评估供应商财务风险

> 二级工作流「供应商准入工作流」· 三级任务「评估供应商财务风险」· tid `7709037488170274596` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估对象与采购敞口覆盖完整** — 覆盖本批10家供应商，列明年度计划采购额合计7,200万元、月均基准采购额合计600万元/月，并保留每家供应商的类目、供应重要性与月均基准
2. **三表勾稽核验完整且结论正确** — 逐家验证资产=负债+权益、利润表科目闭合、CFO=净利润+折旧摊销+营运资本变动影响+其他经营调整、现金流期末货币资金=资产负债表货币资金；10家均通过，最大差异0.00万元
3. **财务比率计算链准确** — 按公式计算流动比率、速动比率、资产负债率、应收账款周转率、利息保障倍数、CFO/净利润；关键值如S01=2.10/1.40/38.0%/9.00/10.00/1.20，S05=0.95/0.68/78.0%/3.80/1.80/0.40，S…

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

- 本地安装：`cp -r xpert-skills/7709037488170274596 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170274596/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
