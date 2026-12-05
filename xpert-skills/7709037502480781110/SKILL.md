---
name: xpert-7709037502480781110
description: "商品与内容治理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖平台商品与内容违规从线索核验、证据确认、处置决策到审批提交与留痕的全链路质量门禁。 触发：跟踪违规整改状态、商品与内容治理工作流、治理运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502480781110"
  s2: "商品与内容治理工作流"
  s3: "跟踪违规整改状态"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 跟踪违规整改状态

> 二级工作流「商品与内容治理工作流」· 三级任务「跟踪违规整改状态」· tid `7709037502480781110` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

商品与内容治理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖平台商品与内容违规从线索核验、证据确认、处置决策到审批提交与留痕的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **状态分布准确** — 45件分布：已通过14/待复查5/驳回5/逾期未提交14/期限内未提交6/逾期提交待复查1，百分比标注分母45，未结案件31件
2. **逾期天数计算正确** — 逾期天数自整改期限次日起算至2025-11-10；逾期未提交14件od区间1~23天合计118天；驳回按驳回后5个工作日窗口截止日计od（19/10/5天）；逾期提交按补交日晚于期限天数计（9天）
3. **逾期分级判定正确** — 按TR-02分级：逾期未提交L1(1~7日)×8/L2(8~15日)×4/L3(>15日)×2；L3清单TZ-0025童趣世界V-01(23天)、TZ-0026云朵育儿V-02(19天)；驳回逾期适用同一分级（TZ-0023 od19→L3…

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

- 本地安装：`cp -r xpert-skills/7709037502480781110 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502480781110/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
