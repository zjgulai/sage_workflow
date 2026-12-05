---
name: xpert-7709037502480699190
description: "指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。 触发：发布指标口径版本、指标体系与经营看板工作流、指标治理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502480699190"
  s2: "指标体系与经营看板工作流"
  s3: "发布指标口径版本"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 发布指标口径版本

> 二级工作流「指标体系与经营看板工作流」· 三级任务「发布指标口径版本」· tid `7709037502480699190` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **7项口径变更映射与公式准确性** — 完整覆盖M-01~M-07全部7项变更的v2.4与v3.0公式、兼容性分类（6项Breaking+1项Non-Breaking）、财务主口径标识（M-03/M-07）及上游血缘表
2. **6个月历史数据双口径逐月与加权复算正确** — 2025-07~12共42个指标-月单元及6个月整体值可由附件02独立复算；比率/人效/坪效采用累计分子÷累计分母加权口径，与M-01(24.91%→29.62%)、M-02(94.36%→85.52%)、M-03(¥1,374,500→¥…
3. **门店闭店边界与SH-S01/CD-S01分店钩稽识别** — 准确利用附件02分店明细核验SH-S01在2025-08闭店2天（实际营业29天/自然31天）对M-05坪效的边界影响（8月单月+5.94%显著高于6个月均值+2.61%）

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

- 本地安装：`cp -r xpert-skills/7709037502480699190 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502480699190/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
