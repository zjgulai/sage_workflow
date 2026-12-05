---
name: xpert-7709037526644281107
description: "门店排班与工时工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店分时客流预测、员工可用时段核验、排班编制与劳动规则合规检查的全周期管理。 触发：检查排班劳动规则、门店排班与工时工作流、门店排班专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526644281107"
  s2: "门店排班与工时工作流"
  s3: "检查排班劳动规则"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 检查排班劳动规则

> 二级工作流「门店排班与工时工作流」· 三级任务「检查排班劳动规则」· tid `7709037526644281107` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

门店排班与工时工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店分时客流预测、员工可用时段核验、排班编制与劳动规则合规检查的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审批有效性五要素核验（E1~E5）准确完整** — 核验附件04全部35条审批单：有效27单（77.1%）、无效8单（APR-2026-028~035分别命中E1待审批/已驳回、E3 01-01调休抵扣/日期错配12-27、E4核准4h不足、E5本人自批/店长越权批跨店/普通顾问代批）；无效…
2. **L1~L3同日工时与班次结构核查准确** — 合并同日跨店工时后：L1 4起（E007 11h硬红线虽有3h审批仍违规、E015 9h驳回、E026 10h错日、E017撞班12h）；L2 3起（E017双店撞班、E028/E036同店分裂班）；L3 4起（E008跨周10.5h、E0…
3. **L4~L5周累计工时与跨周连班审批联动准确** — 合并跨店工时与12-28前序连班天数：L4 4起（E009 50h>48h硬红线虽有10h审批仍违规、E027/E043 48h审批权限无效、E037 48h批4h不足）；L5 4起（E019 2+5=7连天≥7硬红线、E027/E037/…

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

- 本地安装：`cp -r xpert-skills/7709037526644281107 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526644281107/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
