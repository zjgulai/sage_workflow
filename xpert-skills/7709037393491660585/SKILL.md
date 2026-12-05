---
name: xpert-7709037393491660585
description: "客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。 触发：收集客户高频问题、客服知识与话术工作流、客服知识运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037393491660585"
  s2: "客服知识与话术工作流"
  s3: "收集客户高频问题"
  experts: ["AGT-036", "AGT-039"]
  source: xpert-answer-pack
---
# 收集客户高频问题

> 二级工作流「客服知识与话术工作流」· 三级任务「收集客户高频问题」· tid `7709037393491660585` · 隶属专家 AGT-036, AGT-039 · 状态 ready

## 技能说明

客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **无效工单识别与清洗完整正确** — 原始工单146件必须拆分为无效12件、周期外7件、当月有效127件；无效分类为测试工单3件；内部工单3件；文本过短2件；广告骚扰2件；非售后业务2件
2. **问题簇归并判定正确** — 去重后问题次分布为漏尿与吸收不足17次/16.666667%；皮肤刺激与红屁屁15次/14.705882%；尺码不适与换码14次/13.725490%；包装破损与脏污11次/10.784314%；物流配送异常10次/9.803922%；少发…
3. **归并分歧边界判例处理正确** — 归并分歧涉及有效工单21件、问题次12次；尺码摩擦归尺码，皮肤敏感归皮肤，尺码偏大导致漏尿归尺码，吸收不足归漏尿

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

- 本地安装：`cp -r xpert-skills/7709037393491660585 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037393491660585/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
