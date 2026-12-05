---
name: xpert-7709037514233253673
description: "商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品安全事件从报告接收、证据核验、受影响批次识别到召回范围界定的全链路质量门禁。 触发：识别受影响商品批次、商品安全事件与召回工作流、商品安全专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233253673"
  s2: "商品安全事件与召回工作流"
  s3: "识别受影响商品批次"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 识别受影响商品批次

> 二级工作流「商品安全事件与召回工作流」· 三级任务「识别受影响商品批次」· tid `7709037514233253673` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品安全事件从报告接收、证据核验、受影响批次识别到召回范围界定的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **事件定性与召回级别正确** — 引用检测结果1,420mg/kg vs 内控限值800mg/kg，说明贴肤刺激风险；按H×E×P=3×4×2=24判二级召回，并给出24h冻结/48h通知口径
2. **原料闭环完整准确** — 给出RM-SAP-2510-07入库3,600kg=领用2,880kg+未领用660kg+检验留样60kg，并列明6笔领用各480kg进入6个污染芯体批
3. **半成品物料平衡正确** — 按12g/片核算：6个污染芯体批投料240,000片=合格237,000片+损耗/留样3,000片；合格237,000片=投产229,000片+未投产库存8,000片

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

- 本地安装：`cp -r xpert-skills/7709037514233253673 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233253673/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
