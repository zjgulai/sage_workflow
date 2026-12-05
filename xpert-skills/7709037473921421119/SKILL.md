---
name: xpert-7709037473921421119
description: " 触发：更新订单处理状态、交易异常处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473921421119"
  s2: "交易异常处理工作流"
  s3: "更新订单处理状态"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 更新订单处理状态

> 二级工作流「交易异常处理工作流」· 三级任务「更新订单处理状态」· tid `7709037473921421119` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则口径与币种汇率锁定准确** — 准确引用ST-01~ST-08规则框架，明确46笔总订单规模（$7,750.00 / ¥55,025.00）、USD主口径与USD/CNY=7.10基准汇率、>=200.00 USD高额审批门槛与30分钟同步超时阈值
2. **ST-01状态机合法性拦截准确** — 准确识别全部6笔状态机违规单：非法跨态4笔（BF25-US-035/036/037/038）与终态逆转2笔（BF25-US-039 CANCELLED->READY_TO_SHIP、BF25-US-040 SHIPPED->CANCELLE…
3. **ST-02凭证与高额审批门禁准确** — 准确拦截6笔缺凭证或未审批订单：缺凭证2笔（BF25-US-041/042）、凭证不匹配2笔（BF25-US-043/044）、高额>=200USD缺主管审批2笔（BF25-US-045 $289.00待审批、BF25-US-046 $24…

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

- 本地安装：`cp -r xpert-skills/7709037473921421119 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473921421119/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
