---
name: xpert-7709037488170569508
description: "客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。 触发：编写客服知识条目、客服知识与话术工作流、客服知识专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170569508"
  s2: "客服知识与话术工作流"
  s3: "编写客服知识条目"
  experts: ["AGT-036", "AGT-039"]
  source: xpert-answer-pack
---
# 编写客服知识条目

> 二级工作流「客服知识与话术工作流」· 三级任务「编写客服知识条目」· tid `7709037488170569508` · 隶属专家 AGT-036, AGT-039 · 状态 ready

## 技能说明

客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **模板必填字段核验完整且口径正确** — 24条均须核验14个必填字段，共336个判定单元格；已填328、缺失8，缺失条目4条
2. **事实引用逐链追溯正确** — 44条引用链接中有效40条、失效4条；状态未批准2、已过期1、SKU不匹配1
3. **硬红线识别与阻断正确** — 硬红线命中3条、5个词条；R05命中100%和零风险，R11命中最安全，R21命中治疗和预防疾病，均须阻断禁入库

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

- 本地安装：`cp -r xpert-skills/7709037488170569508 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170569508/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
