---
name: xpert-7709037424864792362
description: "内部控制与审计工作流是「财务/审计」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内部控制识别、控制测试、缺陷整改跟踪与审计证据管理的全链路质量门禁。 触发：识别零售关键控制、内部控制与审计工作流、内部审计经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037424864792362"
  s2: "内部控制与审计工作流"
  s3: "识别零售关键控制"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 识别零售关键控制

> 二级工作流「内部控制与审计工作流」· 三级任务「识别零售关键控制」· tid `7709037424864792362` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

内部控制与审计工作流是「财务/审计」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内部控制识别、控制测试、缺陷整改跟踪与审计证据管理的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **36个控制点三档分类完整执行** — 对附件02全部36个控制点逐一判定关键控制22项/辅助控制11项/一般控制3项，三档清单完整无遗漏；关键控制分布为F1五项（OD-01/02/03/05/06）、F2六项（PK-01/02/03/05/06/07）、F3三项（TR-01/0…
2. **FC-R02判定矩阵正确应用** — 高风险流程（F1/F2/F5）频率∈{实时,按单,日}为候选；中风险流程（F3在途/F4签收）须频率达标且金额阈值≠"—"；低风险F6全部一般。关键中风险判定：TR-01/TR-02/TR-06与DL-01/DL-03/DL-05共6项（均…
3. **FC-R03重要断言门槛识别** — 识别OD-04接单超时自动关单与PK-04取货时效监控为仅由FC-R03降级的控制：高风险流程+实时频形式达标，但仅覆盖一般断言"截止性"（F1/F2截止性重要性=一般），无重要断言覆盖，降为辅助控制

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

- 本地安装：`cp -r xpert-skills/7709037424864792362 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037424864792362/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
