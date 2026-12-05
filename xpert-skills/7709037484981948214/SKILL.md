---
name: xpert-7709037484981948214
description: "商品内容与合规审核工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品卖点提取、内容合规审核、宣称依据核验与审核结论记录的全链路质量门禁。 触发：记录商品内容审核结论、商品内容与合规审核工作流、商品内容审核专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484981948214"
  s2: "商品内容与合规审核工作流"
  s3: "记录商品内容审核结论"
  experts: ["AGT-044", "AGT-022"]
  source: xpert-answer-pack
---
# 记录商品内容审核结论

> 二级工作流「商品内容与合规审核工作流」· 三级任务「记录商品内容审核结论」· tid `7709037484981948214` · 隶属专家 AGT-044, AGT-022 · 状态 ready

## 技能说明

商品内容与合规审核工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品卖点提取、内容合规审核、宣称依据核验与审核结论记录的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审核范围与四触点锁定正确** — 必须覆盖2026-12-01 TikTok Shop UK批次12个脚本、48条触点证据；口播、字幕、画面、商品卡各12条
2. **五类问题与无问题识别正确** — 安全功效承诺3、医疗/治疗暗示3、绝对化与竞品贬低9、价格促销误导8、标识信息缺失13、无问题12；每条必须引用证据编号和规则编号
3. **触点证据链与规则引用完整** — 48条均须保留规则编号、证据编号、证据等级、法务敏感标记；法务敏感且证据等级<3的6条必须可定位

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

- 本地安装：`cp -r xpert-skills/7709037484981948214 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484981948214/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
