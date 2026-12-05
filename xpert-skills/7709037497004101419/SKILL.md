---
name: xpert-7709037497004101419
description: "指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。 触发：配置经营数据看板、指标体系与经营看板工作流、BI配置工程师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497004101419"
  s2: "指标体系与经营看板工作流"
  s3: "配置经营数据看板"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 配置经营数据看板

> 二级工作流「指标体系与经营看板工作流」· 三级任务「配置经营数据看板」· tid `7709037497004101419` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-01~R-04与R-06指标卡片编排与口径审计完整准确** — 逐卡审计附件01全部26张草案卡片，检出合规16张（61.54%）、违规10张（P0 4张/P1 6张）：CRD-03(IND-98废止)、CRD-22(IND-99废止)、CRD-25(IND-X01野指标)、CRD-11(未剔除退款)、…
2. **比率指标加权口径与核心经营指标重算正确（纯CNY）** — 基于附件03 30行门店流水与15行私域流水重算，全渠道净GMV ¥1,493,494.00、退款率3.9%、贡献毛利率48.0%；门店净销¥814,124.00（SH-S01 ¥457,790.00/SPLH ¥380.22/O2O准时9…
3. **R-05~R-07三级RBAC行列权限审计与隔离方案完整** — 逐条审核附件02 24条配置（8角色×3层），判定合规17条（70.83%）、违规7项（越权6项+欠配1项，共10个细分标签）：PERM-09欠配L3、PERM-11华东RLS越权CD-S01、PERM-15西南L3泄露财务机密、PERM-…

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

- 本地安装：`cp -r xpert-skills/7709037497004101419 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497004101419/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
