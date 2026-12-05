---
name: xpert-7709037494034452260
description: "商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。 触发：识别商家异常经营、商家风险治理工作流、平台风控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494034452260"
  s2: "商家风险治理工作流"
  s3: "识别商家异常经营"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 识别商家异常经营

> 二级工作流「商家风险治理工作流」· 三级任务「识别商家异常经营」· tid `7709037494034452260` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **线索驱动场景边界识别正确** — 明确本任务是消费者投诉/竞品举报/内部风控线索三类触发的定向核查，不写成例行巡检或大促实时监控；说明初筛通过不等于异常成立
2. **初筛规则应用与计数闭合** — 按SC-01~SC-06判定17条通过、7条驳回，通过率70.833%；分来源通过为消费者8/竞品4/内部5
3. **定向取证动作完整** — 17条通过线索各执行3项取证动作，共51项；证据指向支持29、反驳10、不足12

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

- 本地安装：`cp -r xpert-skills/7709037494034452260 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494034452260/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
