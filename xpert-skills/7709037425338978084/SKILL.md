---
name: xpert-7709037425338978084
description: "客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。 触发：检索客户订单信息、客户咨询处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425338978084"
  s2: "客户咨询处理工作流"
  s3: "检索客户订单信息"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 检索客户订单信息

> 二级工作流「客户咨询处理工作流」· 三级任务「检索客户订单信息」· tid `7709037425338978084` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **输入范围与数据血缘正确** — 正确识别本批范围为30条咨询、43张订单/47条明细行、20个客户、24个SKU；明确使用附件01~05，未引入附件外订单、客户或规则
2. **订单号归一化匹配正确** — 4条订单号输入按NFKC、去分隔符、O/o纠0处理；Q06/Q08/Q16精确命中并定位，Q19无精确匹配转人工复核；全程禁止模糊匹配
3. **客户标识交叉验证正确** — 逐条记录手机号精确/尾号、昵称、收货人命中客户与维度；验证结果为通过24、部分通过2、冲突2、歧义1、未命中1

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

- 本地安装：`cp -r xpert-skills/7709037425338978084 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425338978084/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
