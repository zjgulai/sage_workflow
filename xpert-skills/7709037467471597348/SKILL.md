---
name: xpert-7709037467471597348
description: " 触发：识别客户生命周期阶段、客户生命周期运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471597348"
  s2: "客户生命周期运营工作流"
  s3: "识别客户生命周期阶段"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 识别客户生命周期阶段

> 二级工作流「客户生命周期运营工作流」· 三级任务「识别客户生命周期阶段」· tid `7709037467471597348` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **RFM+B打分完整执行** — 对96名客户逐人计算R/F/M/B分（R按最近下单天数5档、F按订单数≥6/4~5/3/2/1、M按GMV≥400/250/120/50四线、B按近90天行为事件≥10/6~9/3~5/1~2/0）与RFM总分（3~15），打分明细96行且…
2. **7阶段判定完整且分布正确** — 按LC-206~213基础阶段+LC-214上浮后输出最终分布=新客期20/成长期22/成熟期8/忠诚期9/沉睡期11/预流失期13/流失期13，合计96；占比20.8/22.9/8.3/9.4/11.5/13.5/13.5%（分母=96）
3. **判定优先级与边界值处理正确** — 正确应用LC-206优先级与天数分界：CU-011最近下单2025-06-03=181天→流失、CU-014 06-04=180天→预流失、CU-023 09-01=91天→预流失、CU-027 09-02=90天→沉睡、CU-034 10…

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

- 本地安装：`cp -r xpert-skills/7709037467471597348 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471597348/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
