---
name: xpert-7709037531723239222
description: "门店开业筹备工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新店选址评估、投资预算测算、证照办理、里程碑排期、审批材料编制与开业筹备的全链路管理。 触发：提交门店开业审批、门店开业筹备工作流、门店开发专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723239222"
  s2: "门店开业筹备工作流"
  s3: "提交门店开业审批"
  experts: ["AGT-025", "AGT-024"]
  source: xpert-answer-pack
---
# 提交门店开业审批

> 二级工作流「门店开业筹备工作流」· 三级任务「提交门店开业审批」· tid `7709037531723239222` · 隶属专家 AGT-025, AGT-024 · 状态 ready

## 技能说明

门店开业筹备工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新店选址评估、投资预算测算、证照办理、里程碑排期、审批材料编制与开业筹备的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **六要件逐项核验完整且口径正确** — 3个搬迁改造项目均须完成K1~K6判定，共18项；通过11项、未通过7项；不得跳过任一要件或用总分替代逐项判定
2. **门槛指标逐项核对正确** — 5项门槛×3项目=15项子核对全部列出；P-02仅迁移率承诺82%<85%未过，P-03停业15>14天、双轨35>30天、窗口9>7天三项未过
3. **审批材料齐套性检查正确** — 24项材料（8项×3项目）逐项核对；有效21项、待补正2项、未提交1项；P-01为8/8、P-02为7/8（W-02待补正）、P-03为6/8（W-06待补正+W-08未提交）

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

- 本地安装：`cp -r xpert-skills/7709037531723239222 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723239222/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
