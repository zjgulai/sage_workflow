---
name: xpert-7709037506008338212
description: "客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。 触发：检索客户订单信息、客户咨询处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506008338212"
  s2: "客户咨询处理工作流"
  s3: "检索客户订单信息"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 检索客户订单信息

> 二级工作流「客户咨询处理工作流」· 三级任务「检索客户订单信息」· tid `7709037506008338212` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **检索范围与优先级口径正确** — 明确基准时间2025-11-12 10:00、咨询72条、订单主数据460单、窗口2025-10-20 00:00~2025-11-12 09:59；按L1>L2>L2-SKU>L2-X>L3>L4执行，不跳级
2. **订单号归一化与L1匹配正确** — 24条L1，占33.3%；归一化规则为去空白、连字符、下划线和开头“订单号/order/no/#”等前缀，字母转大写，不删除内部字母；连字符、空格分组、#前缀、小写、order/order:前缀、中文前缀变体均能命中
3. **客户标识交叉验证正确** — 以会员ID为主键、手机号后4位和买家昵称为交叉校验项；L2渠道内唯一命中12条，L2-X跨渠道唯一命中4条；2条未完成实名核验命中但复核，2条手机号后4位不一致复核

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

- 本地安装：`cp -r xpert-skills/7709037506008338212 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506008338212/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
