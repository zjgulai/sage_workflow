---
name: xpert-7709037500568112939
description: "商家清退工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核验、未结订单识别、待结款项测算与清退执行的全链路质量门禁。 触发：计算商家待结款项、商家清退工作流、平台清退专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500568112939"
  s2: "商家清退工作流"
  s3: "计算商家待结款项"
  experts: ["AGT-024", "AGT-027"]
  source: xpert-answer-pack
---
# 计算商家待结款项

> 二级工作流「商家清退工作流」· 三级任务「计算商家待结款项」· tid `7709037500568112939` · 隶属专家 AGT-024, AGT-027 · 状态 ready

## 技能说明

商家清退工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核验、未结订单识别、待结款项测算与清退执行的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **订单净额逐笔计算正确** — 40笔订单均按订单金额-佣金-支付手续费-物流补贴成本+平台补贴收入+调整金额计算；佣金和支付手续费分别按订单金额及适用费率ROUND至2位
2. **A/B/D/E/U分类规则适用正确** — A=已完成且无未决售后；B=在途或账期未到；D=取消或未收款；E=完成但有退款冲回；U=风控或争议冻结；五类互斥且全覆盖
3. **本期订单应付范围判定正确** — 只有A/E计入本期订单应付；A类净额12996.03、E类净额5195.63，合计18191.66；B/D/U合计17笔剔除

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

- 本地安装：`cp -r xpert-skills/7709037500568112939 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500568112939/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
