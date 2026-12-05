---
name: xpert-7709037448731823915
description: " 触发：制定店铺流量计划、店铺经营计划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448731823915"
  s2: "店铺经营计划工作流"
  s3: "制定店铺流量计划"
  experts: ["AGT-021", "AGT-001"]
  source: xpert-answer-pack
---
# 制定店铺流量计划

> 二级工作流「店铺经营计划工作流」· 三级任务「制定店铺流量计划」· tid `7709037448731823915` · 隶属专家 AGT-021, AGT-001 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **GMV分解链与同比基数正确** — 明确2024基数8,640,000元=800,000UV×4.5%×240元；2025目标12,000,000元=1,000,000UV×5.0%×240元、订单50,000笔；增长链UV+25.0%、转化率+0.5pp（相对+11.1%）…
2. **季节指数与大促权重依据正确** — 使用9月日均GMV128,000元×11月季节指数1.34×19天=季节基线3,258,880元；目标/基线=3.68×；说明双11是战役权重而非日常外推
3. **付费/免费/私域配比闭合** — 免费390,000UV+私域190,000UV先锁定，付费补差420,000UV；最终UV配比42.0%/39.0%/19.0%；订单17,650/18,400/13,950合计50,000；GMV 4,239,600/4,226,800/…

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

- 本地安装：`cp -r xpert-skills/7709037448731823915 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448731823915/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
