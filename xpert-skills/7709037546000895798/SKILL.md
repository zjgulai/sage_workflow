---
name: xpert-7709037546000895798
description: " 触发：处理消费者数据请求、消费者与数据合规工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037546000895798"
  s2: "消费者与数据合规工作流"
  s3: "处理消费者数据请求"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 处理消费者数据请求

> 二级工作流「消费者与数据合规工作流」· 三级任务「处理消费者数据请求」· tid `7709037546000895798` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **处置范围与四级结论正确** — 覆盖全部10件升级疑难件（ESC-01~10），逐件给出四级结论且分布=准予3/部分准予5/补证后准予1/驳回1；准予=ESC-02/04/09、驳回=ESC-06、补证=ESC-08
2. **身份与监护核验判定正确** — 核验通过9件/不通过1件；ESC-02儿童8岁<14周岁凭出生医学证明+户口簿监护成立；ESC-08少年15岁≥14周岁且祖母户口簿非同一户无监护文书→不通过并给出补证清单（法定监护证明或父母授权+本人书面同意，补证期10个工作日）
3. **注销争议处置正确** — ESC-01存在在途订单+退款中→部分准予，注销延后至履约闭环后30日内（2026-01-21前），交易记录电商法留存3年去标识化隔离，营销画像即删；ESC-10风控冻结不阻却注销但钱包余额¥1,286.50先提现验证，AML留存5年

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

- 本地安装：`cp -r xpert-skills/7709037546000895798 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037546000895798/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
