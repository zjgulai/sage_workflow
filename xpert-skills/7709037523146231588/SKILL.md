---
name: xpert-7709037523146231588
description: " 触发：提交供需方案审批、销售与运营计划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523146231588"
  s2: "销售与运营计划工作流"
  s3: "提交供需方案审批"
  experts: ["AGT-016", "AGT-025"]
  source: xpert-answer-pack
---
# 提交供需方案审批

> 二级工作流「销售与运营计划工作流」· 三级任务「提交供需方案审批」· tid `7709037523146231588` · 隶属专家 AGT-016, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **要件核验执行（四段16要素）** — 正确对照附件02四段要件规范逐要素核验附件01要件自查登记：区分必备/选备级别，判定REQ-S3采购到货计划必备缺失→要件核验不通过，REQ-G4缺口原因归因与REQ-R3资源需求测算选备缺失记待补充，REQ-D4/REQ-R4已提交，汇总…
2. **SKU×月供需明细测算与记录级勾稽** — 以附件03需求台账与附件04供给台账建立12个SKU×3个月=36行索引，逐行复算需求量/需求金额、供给量（自产+外协+采购到货+期初库存结转）/供给金额、缺口量=需求量-供给量（保留符号）、缺口率、覆盖率、缺口金额=缺口量×需求单价；合计…
3. **缺口分级判定与恰压线处理** — 按SKU三个月合计口径计算缺口率并四级分级：>20%严重、(10%,20%]中等、(0,10%]轻微、≤0无缺口（结余）；BB-TY-001 33.0000%、BB-DR-003 28.0000%、BB-SL-001 25.0000%、BB…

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

- 本地安装：`cp -r xpert-skills/7709037523146231588 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523146231588/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
