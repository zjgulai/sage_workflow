---
name: xpert-7709037487876280127
description: "退换货与退款工作流是「售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退换货受理、审核、退货物流、质检、退款执行与状态流转的全链路售后管理。 触发：更新售后处理状态、退换货与退款工作流、售后客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487876280127"
  s2: "退换货与退款工作流"
  s3: "更新售后处理状态"
  experts: ["AGT-037", "AGT-020"]
  source: xpert-answer-pack
---
# 更新售后处理状态

> 二级工作流「退换货与退款工作流」· 三级任务「更新售后处理状态」· tid `7709037487876280127` · 隶属专家 AGT-037, AGT-020 · 状态 ready

## 技能说明

退换货与退款工作流是「售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退换货受理、审核、退货物流、质检、退款执行与状态流转的全链路售后管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **状态机建模与流转口径复算正确** — 42单须按售后类型建立状态机路径并核对应走路径：退货退款/换货含受理→审核→待退货→退货在途→退货签收→质检完成→退款执行/换货发货→已完成，维修含受理→审核→待寄修→寄修在途→维修签收→维修完成→已完成；末事件状态=序号最大事件到达状态
2. **事件触发流转匹配判定正确** — 247条事件须逐条判定迁移合法性、序号连续性与时间顺序：非法迁移2条（AS-2419、AS-2442）、时间倒序1条（AS-2420）、序号缺口1单（AS-2414）
3. **SLA时效核算口径正确** — 242个售后单×阶段行须按起止里程碑计算实际时长并判定时效状态：达标159、未到达33、不适用30、进行中-超时16、数据异常3、超时1；超时环节合计20个涉及19单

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

- 本地安装：`cp -r xpert-skills/7709037487876280127 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487876280127/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
