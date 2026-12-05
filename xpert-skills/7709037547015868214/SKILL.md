---
name: xpert-7709037547015868214
description: "店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。 触发：制定店铺活动日历、店铺经营计划工作流、大促运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037547015868214"
  s2: "店铺经营计划工作流"
  s3: "制定店铺活动日历"
  experts: ["AGT-021", "AGT-001"]
  source: xpert-answer-pack
---
# 制定店铺活动日历

> 二级工作流「店铺经营计划工作流」· 三级任务「制定店铺活动日历」· tid `7709037547015868214` · 隶属专家 AGT-021, AGT-001 · 状态 ready

## 技能说明

店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **周期、目标与漏斗勾稽正确** — 明确Q3=2026-07-01~09-30共92天，W01~W12各7天、W13为8天；无活动基线GMV=48,858,387.00元；月度目标17,300,000+16,950,000+15,950,000=50,200,000元；较20…
2. **固定锚点与会员节奏完整** — 排入MB-07 07-17~19、MB-08 08-18~20、MB-09 09-18~20和PF-99 09-08~11；会员容量194,780.00/198,675.60/202,571.20元，测算增量179,507.56/167,4…
3. **冲突、冻结带与节奏判断正确** — CD-04与MB-08间隔1天<4天剔除；CD-05触碰09-05~09-14冻结带并与PF-99间隔3天剔除；CL-01与CL-02开始日相隔16天≥14天；CL-04与MB-09间隔4天，节奏本身达标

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

- 本地安装：`cp -r xpert-skills/7709037547015868214 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037547015868214/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
