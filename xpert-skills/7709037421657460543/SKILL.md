---
name: xpert-7709037421657460543
description: "内部控制与审计工作流是「财务/审计」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内部控制识别、控制测试、缺陷整改跟踪与审计证据管理的全链路质量门禁。 触发：识别零售关键控制、内部控制与审计工作流、内部审计经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037421657460543"
  s2: "内部控制与审计工作流"
  s3: "识别零售关键控制"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 识别零售关键控制

> 二级工作流「内部控制与审计工作流」· 三级任务「识别零售关键控制」· tid `7709037421657460543` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

内部控制与审计工作流是「财务/审计」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内部控制识别、控制测试、缺陷整改跟踪与审计证据管理的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **40个控制点三档分类完整执行** — 对附件02全部40个控制点逐一判定：关键控制16项/一般控制19项/要素支撑控制5项，三档清单完整无遗漏；关键控制分布为采购3项（PO-01/02/05）、入库4项（RC-01/02/05/07）、销售4项（SO-01/02/03/05）、…
2. **KC-R02判定矩阵正确应用** — COSO要素∈{控制环境CE,风险评估RA}的5项控制（PO-08/RC-08/SO-07/PO-07/AF-07）直接定位要素支撑；其余要素先过断言门槛（≥1项高重要性断言为候选）再过频率门槛（{实时,按单,日}达标；{周,月}须金额阈值…
3. **关键控制清单名单准确** — 关键控制16项名单完整正确：PO-01、PO-02、PO-05、RC-01、RC-02、RC-05、RC-07、SO-01、SO-02、SO-03、SO-05、AR-01、AR-02、AR-05、AF-01、AF-02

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

- 本地安装：`cp -r xpert-skills/7709037421657460543 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037421657460543/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
