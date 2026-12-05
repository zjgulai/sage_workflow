---
name: xpert-7709037497003183915
description: "零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。 触发：跟踪产品开发状态、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497003183915"
  s2: "零售产品需求与发布工作流"
  s3: "跟踪产品开发状态"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 跟踪产品开发状态

> 二级工作流「零售产品需求与发布工作流」· 三级任务「跟踪产品开发状态」· tid `7709037497003183915` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **专项全覆盖与状态总览完整性** — 对附件01全部3个项目（WP-01~WP-03）逐一给出当前阶段、下一里程碑、最大逾期天数与项目状态判定，无遗漏无新增
2. **当前阶段判定正确（DC-01）** — 当前阶段=已完成里程碑中编号最大者对应阶段：WP-01=实施（M3数据迁移）待M4、WP-02=实施（M3前端开发）待M4、WP-03=联调（M4渠道联调，M1/M2/M4已完成）待M5
3. **偏差与逾期计算口径正确（DC-02）** — 未完成里程碑且计划日<2025-12-19→逾期=基准日-计划日；已完成里程碑偏差=实际-计划（正负均列）且不计逾期；逾期里程碑共3条：WP-01 M4=9天、WP-01 M5=2天、WP-03 M3=3天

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

- 本地安装：`cp -r xpert-skills/7709037497003183915 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497003183915/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
