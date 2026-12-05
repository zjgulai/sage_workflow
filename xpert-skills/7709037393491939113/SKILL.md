---
name: xpert-7709037393491939113
description: "设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。 触发：识别作业安全风险、设施与作业安全治理工作流、安全管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037393491939113"
  s2: "设施与作业安全治理工作流"
  s3: "识别作业安全风险"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 识别作业安全风险

> 二级工作流「设施与作业安全治理工作流」· 三级任务「识别作业安全风险」· tid `7709037393491939113` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **作业环节分解完整（JHA结构）** — 4环节（收货/分拣/打包/装卸）×各5步骤=20个作业步骤，JHA-01~20与步骤一一对应，危险源类型覆盖叉车/人工搬运/锐器/货架倾倒/化学品/锂电/机械/高处/高差/车辆/触电/照明/职业健康
2. **事故数归集口径正确（JJ-02）** — 按「作业环节+危险源类型」在2025-07-20~2026-01-20窗口统计事故与险情合计数n：n≥3共5项（JHA-01/04/07/16/19）、n=1~2共11项、n=0共4项（JHA-06/11/12/15）
3. **可能性修正执行正确（JJ-02）** — n≥3→L=min(5,L0+1)共5项：JHA-01:4→5、JHA-04:3→4、JHA-07:4→5、JHA-16:4→5、JHA-19:3→4；n=1~2→L=L0标注有事故史共11项；n=0→L=L0共4项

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

- 本地安装：`cp -r xpert-skills/7709037393491939113 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037393491939113/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
