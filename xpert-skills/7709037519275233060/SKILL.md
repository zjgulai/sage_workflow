---
name: xpert-7709037519275233060
description: "退货逆向履约工作流是“供应链与履约”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退货从RMA授权、逆向物流运输、收货签收、质检分级到差异核实与回库上架的全链路质量门禁。 触发：识别退货收货差异、退货逆向履约工作流、逆向履约专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519275233060"
  s2: "退货逆向履约工作流"
  s3: "识别退货收货差异"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 识别退货收货差异

> 二级工作流「退货逆向履约工作流」· 三级任务「识别退货收货差异」· tid `7709037519275233060` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

退货逆向履约工作流是“供应链与履约”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退货从RMA授权、逆向物流运输、收货签收、质检分级到差异核实与回库上架的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **四维比对完整性与口径正确** — 30行预期明细须逐行完成SKU/数量/等级/配件四维判定；差异行18行、无差异行12行；不得跳行或合并行
2. **SKU不符与数量差异判定正确** — SKU不符2行（RMA-2603 L1实收宽口径款、RMA-2608 L1实收湿巾）；数量差异6行=少收4（含整行未收1）+多收2
3. **等级降级与残值率判定正确** — 9行等级降级：S→B两行、S→C两行、A→B两行、S→A两行（含数量复合行）、A→C一行；残值率按1.00/0.90/0.60/0.00取值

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

- 本地安装：`cp -r xpert-skills/7709037519275233060 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519275233060/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
