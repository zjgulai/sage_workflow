---
name: xpert-7709037526643855123
description: "客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。 触发：发布客服知识版本、客服知识与话术工作流、客服知识运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526643855123"
  s2: "客服知识与话术工作流"
  s3: "发布客服知识版本"
  experts: ["AGT-036", "AGT-039"]
  source: xpert-answer-pack
---
# 发布客服知识版本

> 二级工作流「客服知识与话术工作流」· 三级任务「发布客服知识版本」· tid `7709037526643855123` · 隶属专家 AGT-036, AGT-039 · 状态 ready

## 技能说明

客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **紧急热修准入判定正确** — 20个发布单元均须完成G1判定；G1通过15个，未通过5个；K-10/K-11/K-13/K-17/K-18必须被识别为不具备紧急热修事实
2. **证据窗口与干扰项清洗正确** — 29条证据须拆分为24条有效计入、3条状态排除、2条窗口外排除；有效权重211、高严重证据19条、S0证据7条
3. **冻结期例外审批合规正确** — 逐单元计算审批年龄；G2通过18个；K-09缺风控合规批准，K-19审批年龄85分钟超过60分钟时效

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

- 本地安装：`cp -r xpert-skills/7709037526643855123 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526643855123/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
