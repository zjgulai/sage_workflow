---
name: xpert-7709037446717968164
description: "商品内容与合规审核工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品卖点提取、内容合规审核、宣称依据核验与审核结论记录的全链路质量门禁。 触发：核验商品宣称依据、商品内容与合规审核工作流、商品内容专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717968164"
  s2: "商品内容与合规审核工作流"
  s3: "核验商品宣称依据"
  experts: ["AGT-044", "AGT-022"]
  source: xpert-answer-pack
---
# 核验商品宣称依据

> 二级工作流「商品内容与合规审核工作流」· 三级任务「核验商品宣称依据」· tid `7709037446717968164` · 隶属专家 AGT-044, AGT-022 · 状态 ready

## 技能说明

商品内容与合规审核工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品卖点提取、内容合规审核、宣称依据核验与审核结论记录的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **宣称与证据逐条匹配正确** — 24条均须核对型号、批次、材质、US市场、测试项目、检测范围、报告/认证/批次有效期；不得以同型号其他批次或EU报告替代
2. **四类结论与优先级正确** — 禁用宣称优先；其余先超范围、再需补证、最后已证实；分布为已证实9、需补证7、超范围5、禁用宣称3
3. **禁用宣称识别与处置正确** — C-22、C-23、C-24为禁用宣称，涉及100%安全无毒或所有宝宝绝不过敏，必须删除/改稿且不得以检测报告豁免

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

- 本地安装：`cp -r xpert-skills/7709037446717968164 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717968164/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
