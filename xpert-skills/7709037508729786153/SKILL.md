---
name: xpert-7709037508729786153
description: "零售数据治理工作流是「数据与分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖零售经营数据的标准定义、质量规则、血缘追踪、访问权限分配与审计整改的全周期治理。 触发：追踪数据血缘关系、零售数据治理工作流、数据治理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037508729786153"
  s2: "零售数据治理工作流"
  s3: "追踪数据血缘关系"
  experts: ["AGT-045", "AGT-046"]
  source: xpert-answer-pack
---
# 追踪数据血缘关系

> 二级工作流「零售数据治理工作流」· 三级任务「追踪数据血缘关系」· tid `7709037508729786153` · 隶属专家 AGT-045, AGT-046 · 状态 ready

## 技能说明

零售数据治理工作流是「数据与分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖零售经营数据的标准定义、质量规则、血缘追踪、访问权限分配与审计整改的全周期治理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **血缘链状态矩阵正确** — 24条链=完整13、断链5、未登记3、口径冲突3；断链=LIN-GMV-C04/LIN-REV-C06/LIN-GP-C02/LIN-RET-C03/LIN-RET-C06，未登记=LIN-GMV-C05/LIN-REV-C05/LIN-G…
2. **期末作业失败与接口停用断链识别** — 识别LIN-GMV-C04 Amazon分区缺失、LIN-REV-C06 UK GL期末截止性调整批次为空、LIN-RET-C06 TikTok API停用；量化影响分别为1,271,163.28元、111,576.04元、0.2744个百…
3. **字段映射失效断链识别** — 识别LIN-GP-C02 inbound_freight_alloc更名失效导致入库运费少计272,691.10元；识别LIN-RET-C03 aftersale_order_cnt更名失效导致退货率低估1.6236个百分点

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

- 本地安装：`cp -r xpert-skills/7709037508729786153 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037508729786153/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
