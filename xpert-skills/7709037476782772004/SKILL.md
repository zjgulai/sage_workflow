---
name: xpert-7709037476782772004
description: "订单履约监控工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单承诺时效计算、履约节点监控、异常状态更新与延误识别的全链路时效管理。 触发：识别订单履约延误、订单履约监控工作流、履约分析专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476782772004"
  s2: "订单履约监控工作流"
  s3: "识别订单履约延误"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 识别订单履约延误

> 二级工作流「订单履约监控工作流」· 三级任务「识别订单履约延误」· tid `7709037476782772004` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

订单履约监控工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单承诺时效计算、履约节点监控、异常状态更新与延误识别的全链路时效管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **延误判定口径与承诺时效计算正确** — 承诺时效天数=渠道仓内时效+区域干线时效+区域末端时效，承诺送达日=下单日+承诺时效天数；实际送达日>承诺送达日即延误，延误天数=实际送达日-承诺送达日（下限0）；判定基准日2026-11-20、窗口2026-08-01至2026-10-2…
2. **延误订单识别完整且两分类闭合** — 420单全量订单全部完成延误判定，延误78单、准时342单，延误+准时=订单总数420；延误率18.571429%
3. **延误天数计算正确** — 78个延误单延误天数合计360天、平均4.62天、最大20天；延误天数=实际送达日-承诺送达日逐单可复算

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

- 本地安装：`cp -r xpert-skills/7709037476782772004 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476782772004/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
