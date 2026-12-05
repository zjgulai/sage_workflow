---
name: xpert-7709037479513394986
description: "交易异常处理工作流是「交易与支付」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单支付状态核验、交易异常识别、处理规则匹配与升级处置的全链路交易风控管理。 触发：匹配订单处理规则、交易异常处理工作流、订单分流专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479513394986"
  s2: "交易异常处理工作流"
  s3: "匹配订单处理规则"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 匹配订单处理规则

> 二级工作流「交易异常处理工作流」· 三级任务「匹配订单处理规则」· tid `7709037479513394986` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

交易异常处理工作流是「交易与支付」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单支付状态核验、交易异常识别、处理规则匹配与升级处置的全链路交易风控管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **全量订单覆盖与零重复分流** — 52笔国内订单（D12-25001~D12-25052）全部完成唯一规则匹配（R-01~R-12），无漏单、无重复分流，实付总额合计¥43,847.00（纯CNY）
2. **12条规则条件解析与命中分布准确** — R-01(5笔/¥4,880)、R-02(5笔/¥5,265)、R-03(3笔/¥3,038)、R-04(4笔/¥3,563)、R-05(4笔/¥2,236)、R-06(5笔/¥5,984)、R-07(4笔/¥7,420)、R-08(5笔/…
3. **首匹配优先级冲突裁决完整留痕** — 准确识别全部24笔（46.2%）多规则冲突订单，按优先级最小原则胜出，并列示全部满足规则与被压制规则（含4规则冲突D12-25012及7笔3规则冲突）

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

- 本地安装：`cp -r xpert-skills/7709037479513394986 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479513394986/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
