---
name: xpert-7709037451486596918
description: " 触发：生成门店排班方案、门店排班与工时工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451486596918"
  s2: "门店排班与工时工作流"
  s3: "生成门店排班方案"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 生成门店排班方案

> 二级工作流「门店排班与工时工作流」· 三级任务「生成门店排班方案」· tid `7709037451486596918` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **班次工时与薪酬成本口径准确** — 正确采用附件01/02/05口径：M=8.0h/D=4.0h/E=8.0h；常规综合时薪FT=基础×1.20、PT/TEMP=基础×1.00；FT超出40.0h按基础×1.50计加班（不叠加1.20）；12-12正日出勤额外+5.00 CN…
2. **劳动规则L1至L8零违规达成** — 严格满足L1~L8全部硬边界且违规数为0：单日≤1班1岗（L1）、相邻两日间隔≥11h即无E→次日M（L2）、7天内连班≤6天（L3）、FT周工时[32,48]h（L4）、PT仅D班且周≤24h（L5）、TEMP周≤40h且禁SM（L6）、…
3. **优化优先序O1至O3与需求满足率正确** — 在L1~L8零违规及SM 100%满配下达到最大可行满足率：42个店日班次槽满足41槽（97.6%，SH 21/21=100.0%，CD 20/21=95.2%）；实排118/119人次（99.2%）、840.0/844.0h（99.5%）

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

- 本地安装：`cp -r xpert-skills/7709037451486596918 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451486596918/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
