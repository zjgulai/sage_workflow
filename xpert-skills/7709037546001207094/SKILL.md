---
name: xpert-7709037546001207094
description: "零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。 触发：制定零售防损措施、零售损耗与防损工作流、仓储主管"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037546001207094"
  s2: "零售损耗与防损工作流"
  s3: "制定零售防损措施"
  experts: ["AGT-017", "AGT-018"]
  source: xpert-answer-pack
---
# 制定零售防损措施

> 二级工作流「零售损耗与防损工作流」· 三级任务「制定零售防损措施」· tid `7709037546001207094` · 隶属专家 AGT-017, AGT-018 · 状态 ready

## 技能说明

零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **收银异常筛查池复算正确** — 44笔筛查池须逐笔判定F1~F4：异常23笔=确认异常8+核实排除13+未核验2；未核验2笔均为S06（TX-040、TX-044）
2. **异常类型标记与门店汇总闭合** — 四类标记须分别计数：大额现金10笔、折扣超限7笔、小票缺失3笔、金额不符3笔；门店汇总笔数=筛查池44笔
3. **退换审批越权判定正确** — 30笔退换按金额矩阵判定应审批等级，越权4笔：RT-003(S01,1250元店长→应区域经理)、RT-017(S04,1680元店长→应区域经理)、RT-018(S04,260元收银员→应店长)、RT-027(S06,2100元店长→应区…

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

- 本地安装：`cp -r xpert-skills/7709037546001207094 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037546001207094/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
