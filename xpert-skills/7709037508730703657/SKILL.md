---
name: xpert-7709037508730703657
description: " 触发：筛选高风险客户、客户流失预警与召回工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037508730703657"
  s2: "客户流失预警与召回工作流"
  s3: "筛选高风险客户"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 筛选高风险客户

> 二级工作流「客户流失预警与召回工作流」· 三级任务「筛选高风险客户」· tid `7709037508730703657` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **会员池口径与索引完整性** — 正确识别会员主数据池共210条记录、200名有效会员、10名剔除会员（注销5/合并3/测试2）；逐条使用会员编号、等级、渠道、注册日期、账户状态、城市与证据位置建立索引，无遗漏、无重复、无串项。
2. **特征派生与数据口径核验** — 正确推导客单价=近12月消费金额/近12月订单数（无订单按0元，保留2位小数）、沉睡天数=基准日2026-03-31-最近购买日期；近12月窗口=2025-04-01至2026-03-31；累计消费≥近12月消费恒成立。
3. **六项特征分档评分执行** — 正确按附件01分档阈值对六特征取分项分：F1沉睡天数8档、F2订单频次7档、F3客单价7档、F4累计消费7档、F5投诉5档、F6会员等级4档精确匹配；分项分取值0-100，越高风险越高。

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

- 本地安装：`cp -r xpert-skills/7709037508730703657 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037508730703657/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
