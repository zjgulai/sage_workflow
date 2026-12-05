---
name: xpert-7709037451487416118
description: "客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。 触发：发布客服知识版本、客服知识与话术工作流、客服知识运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451487416118"
  s2: "客服知识与话术工作流"
  s3: "发布客服知识版本"
  experts: ["AGT-036", "AGT-039"]
  source: xpert-answer-pack
---
# 发布客服知识版本

> 二级工作流「客服知识与话术工作流」· 三级任务「发布客服知识版本」· tid `7709037451487416118` · 隶属专家 AGT-036, AGT-039 · 状态 ready

## 技能说明

客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **六门槛逐项判定完整且口径正确** — 18条均须完成G1~G6判定，共108项；通过100项、未通过8项；不得用总分、平均分或抽样替代逐条逐门槛判定
2. **证据、测试、合规与西语输入复算正确** — 证据应备63/有效61；测试176/180通过；变更日志139/144字段；西语严重不一致2处；不得漏掉负责人审批、审校签署等状态字段
3. **暂缓与准入判例定位正确** — 准入14条、暂缓4条；暂缓为KB-004、KB-007、KB-012、KB-016；KB-004/G4，KB-007/G2+G5，KB-012/G1+G4，KB-016/G3+G5+G6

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

- 本地安装：`cp -r xpert-skills/7709037451487416118 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451487416118/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
