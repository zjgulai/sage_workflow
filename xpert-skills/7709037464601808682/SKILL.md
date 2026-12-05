---
name: xpert-7709037464601808682
description: "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。 触发：检查跨区域税务差异、零售税务管理工作流、税务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464601808682"
  s2: "零售税务管理工作流"
  s3: "检查跨区域税务差异"
  experts: ["AGT-042"]
  source: xpert-answer-pack
---
# 检查跨区域税务差异

> 二级工作流「零售税务管理工作流」· 三级任务「检查跨区域税务差异」· tid `7709037464601808682` · 隶属专家 AGT-042 · 状态 ready

## 技能说明

零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **样本范围与核对对象完整** — 成交样本必须完整覆盖288条=18个SKU×4个成熟市场×4个渠道；区域组合72个=18×4；市场限于美国、英国、德国、澳大利亚，渠道限于天猫国际、京东国际、抖音跨境、独立站
2. **税后实收统一折算正确** — 逐样本正确计算去税单价、净销量、商品净销售、净应纳税额、平台净代收、商家补留税、税后实收原币与人民币税后实收；人民币税后实收合计2,928,012.14元
3. **含税税外口径区分正确** — 含税样本108条、税外样本180条全部正确识别；含税标价除以(1+税率)还原去税单价，税外标价不除以税率；市场默认口径折算标价用于当前价盘比较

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

- 本地安装：`cp -r xpert-skills/7709037464601808682 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464601808682/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
