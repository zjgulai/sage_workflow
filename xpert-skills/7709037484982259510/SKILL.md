---
name: xpert-7709037484982259510
description: "客户生命周期运营工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、旅程设计、触达编排与效果测算的全链路质量门禁。 触发：设计客户触达旅程、客户生命周期运营工作流、会员运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484982259510"
  s2: "客户生命周期运营工作流"
  s3: "设计客户触达旅程"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 设计客户触达旅程

> 二级工作流「客户生命周期运营工作流」· 三级任务「设计客户触达旅程」· tid `7709037484982259510` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户生命周期运营工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、旅程设计、触达编排与效果测算的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **阶段划分与覆盖正确** — 36,000孕妈池划分为4个互斥阶段：P1孕早期9,000、P2孕中期12,000、P3孕晚期9,600、P4产后0-6月5,400，合计=36,000；流转触发口径=孕周推进进入下一阶段（PS-05）
2. **触达序列设计合理** — 每个阶段有对应序列与步骤（共14步），步骤含触发时点/渠道/动作/券要素；时点为相对入段/分娩/预产期的偏移，内容与阶段品类需求匹配
3. **孕期频控合规校验正确** — 各序列单周最大触达次数P1=2、P2=1、P3=3、P4=1，均≤孕期常规期3次上限；P3含预产期前21天兜底步的最坏重叠计数；产后步骤22:00-08:00禁发Push/SMS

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

- 本地安装：`cp -r xpert-skills/7709037484982259510 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484982259510/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
