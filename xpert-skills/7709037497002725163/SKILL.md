---
name: xpert-7709037497002725163
description: "拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。 触发：测算新客获取成本、拉新与激活工作流、用户增长经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497002725163"
  s2: "拉新与激活工作流"
  s3: "测算新客获取成本"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 测算新客获取成本

> 二级工作流「拉新与激活工作流」· 三级任务「测算新客获取成本」· tid `7709037497002725163` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **新客口径与归因规则执行正确** — 按NC-01~11处理全部口径：新客=去重首单、付费归因7天窗口、自然新客单列、统计窗口60天+双11窗口27天、回收期月内插值口径
2. **品牌防御剔除处理正确** — 天猫10月品牌词防御计划花费¥9,600与归因订单72单按NC-05从拉入口径剔除，天猫拉新成本¥355,700、新客2,728单
3. **无效消耗与达人佣金口径正确** — 千川素材测试无效消耗¥12,800按NC-07保留计入并披露；达人佣金仅新客¥302,400计入、老客¥28,600剔除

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

- 本地安装：`cp -r xpert-skills/7709037497002725163 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497002725163/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
