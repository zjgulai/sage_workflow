---
name: xpert-7709037427801247531
description: "商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。 触发：构建商家风险画像、商家风险治理工作流、平台风控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037427801247531"
  s2: "商家风险治理工作流"
  s3: "构建商家风险画像"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 构建商家风险画像

> 二级工作流「商家风险治理工作流」· 三级任务「构建商家风险画像」· tid `7709037427801247531` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **入池范围与场景边界正确** — 入池商家48家，入驻天数8~90天，六个类目各8家；观察窗口为各商家入驻日至2026-06-05；必须明确本题是新入驻首季度冷启动画像，不是Q4专项全量在管商家池画像
2. **证据充分性与数据稀疏分级正确** — 证据充分性分=50×MIN(订单/30,1)+30×MIN(入驻天数/30,1)+20×覆盖数据族数/5；数据充分25家、数据偏稀疏12家、数据高稀疏11家，稀疏合计23家，占47.916667%
3. **冷启动默认填充规则正确且不误判稀疏为安全** — 数据充分填充0%、数据偏稀疏填充20%、数据高稀疏填充45%；画像分=MAX(观察分,(1-填充权重)×观察分+填充权重×类目先验)；M031主体观察分8.000000、填充后15.650000；M048证据分12.000000且高稀疏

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

- 本地安装：`cp -r xpert-skills/7709037427801247531 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037427801247531/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
