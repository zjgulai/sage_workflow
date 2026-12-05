---
name: xpert-7709037523147132708
description: "组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。 触发：规划门店人力供给、组织与零售人力规划工作流、门店运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523147132708"
  s2: "组织与零售人力规划工作流"
  s3: "规划门店人力供给"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 规划门店人力供给

> 二级工作流「组织与零售人力规划工作流」· 三级任务「规划门店人力供给」· tid `7709037523147132708` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-02一线需求班次测算正确** — 严格按max(时段最低保底, ceil(时段客流/适用定额))逐单元复算126个时段，区分平日定额(21/20/21)与6个活动降额日定额(17/16/17)；一线总需求349班次（LA 133 / NY 127 / SEA 89）
2. **R-03收银与支持岗口径应用正确** — 收银岗按不断档>=1及结账笔数>=双开阈值(28/26/22)升至2班判定，合计162班(56/55/51)；支持岗按AM补货箱数>=阈值升2班、PEAK BOPIS>=阈值配1班、PM仅活动降额日且补货达阈值配1班，合计90班(各店30班…
3. **R-04全职/兼职供给折算与期末考冲击量化** — 仅计「正常可排」状态；FT 400班×1.00=400.00效；PT受期末考停排91班影响由166班降至75班(-54.8%)，其中一线PT 44班×0.80=35.20效，收银17班与支持14班×1.00；常规有效供给合计466.20班（…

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

- 本地安装：`cp -r xpert-skills/7709037523147132708 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523147132708/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
