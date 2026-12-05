---
name: xpert-7709037347878965055
description: "设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。 触发：识别作业安全风险、设施与作业安全治理工作流、安全管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037347878965055"
  s2: "设施与作业安全治理工作流"
  s3: "识别作业安全风险"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 识别作业安全风险

> 二级工作流「设施与作业安全治理工作流」· 三级任务「识别作业安全风险」· tid `7709037347878965055` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **峰值作业判定与可能性修正（RS-02）** — 按附件05作业量比值判档：峰值/常态≥1.8→高8环节（收货验收2.07/上架补货2.60/拣货打包2.80/大促分拣3.00/叉车作业2.78/退货处理2.40/消防通道2.40/月台装卸2.50）共19项执行L=min(5,L0+1)；…
2. **score与等级矩阵判定正确（RS-03）** — score=L×S；等级：≥15重大/9~14较大/4~8一般/≤3可接受；分布=重大17/较大13/一般4/可接受2
3. **事故证据归集口径正确（RS-05a）** — 附件02共20条按危险源类型归集：事故多发(n≥2)7类覆盖19项（人工搬运2/货架倾倒2/消防通道堵塞3/火灾爆炸2/车辆伤害2/触电2/叉车碰撞2）；有事故史(n=1)5类覆盖12项；无事故4类5项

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

- 本地安装：`cp -r xpert-skills/7709037347878965055 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037347878965055/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
