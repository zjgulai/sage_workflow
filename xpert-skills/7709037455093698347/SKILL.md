---
name: xpert-7709037455093698347
description: "商品内容与合规审核工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品卖点提取、内容合规审核、宣称依据核验与审核结论记录的全链路质量门禁。 触发：记录商品内容审核结论、商品内容与合规审核工作流、商品内容审核专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037455093698347"
  s2: "商品内容与合规审核工作流"
  s3: "记录商品内容审核结论"
  experts: ["AGT-044", "AGT-022"]
  source: xpert-answer-pack
---
# 记录商品内容审核结论

> 二级工作流「商品内容与合规审核工作流」· 三级任务「记录商品内容审核结论」· tid `7709037455093698347` · 隶属专家 AGT-044, AGT-022 · 状态 ready

## 技能说明

商品内容与合规审核工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品卖点提取、内容合规审核、宣称依据核验与审核结论记录的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审核范围与市场位置锁定正确** — 必须覆盖Amazon DE市场10个ASIN的30条文本，标题、五点、描述各10条；不得混入其他市场或短视频触点
2. **三类问题识别与无问题标记正确** — 绝对化6条、医疗功效6条、成分暗示10条、无问题8条；每条必须引用附件03对应证据编号
3. **三档结论与标题硬约束正确** — 通过8、修改后复审12、拒绝10；有问题且证据等级3且非标题才可修改后复审，8条标题问题全部拒绝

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

- 本地安装：`cp -r xpert-skills/7709037455093698347 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037455093698347/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
