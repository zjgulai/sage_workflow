---
name: xpert-7709037534777413417
description: "零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。 触发：跟踪产品开发状态、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534777413417"
  s2: "零售产品需求与发布工作流"
  s3: "跟踪产品开发状态"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 跟踪产品开发状态

> 二级工作流「零售产品需求与发布工作流」· 三级任务「跟踪产品开发状态」· tid `7709037534777413417` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **交付物全覆盖与状态总览完整性** — 对附件01全部12个交付物（D-A1~D-C4）逐一给出当前状态、迟交天数、逾期天数与责任归属判定，无遗漏无新增
2. **交付物状态判定正确（TR-01）** — 五类状态按台账+依赖判定：D-A3=逾期未提交、D-A4=等待依赖、D-B3/D-C2=整改中、D-B4/D-C3/D-C4=未到交付期、其余5项=验收通过
3. **逾期与迟交口径正确（TR-02）** — 逾期天数=基准日-计划交付日且仅对逾期未提交计：D-A3=20天；迟交天数=提交日-计划日：D-A2迟5/D-B1迟3/D-B2迟15/D-B3迟7/D-C2迟6共5次累计36天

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

- 本地安装：`cp -r xpert-skills/7709037534777413417 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534777413417/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
