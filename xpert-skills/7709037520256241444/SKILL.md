---
name: xpert-7709037520256241444
description: "门店排班与工时工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店分时客流预测、员工可用时段核验、排班编制与劳动规则合规检查的全周期管理。 触发：核验员工可用时段、门店排班与工时工作流、门店排班专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520256241444"
  s2: "门店排班与工时工作流"
  s3: "核验员工可用时段"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 核验员工可用时段

> 二级工作流「门店排班与工时工作流」· 三级任务「核验员工可用时段」· tid `7709037520256241444` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

门店排班与工时工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店分时客流预测、员工可用时段核验、排班编制与劳动规则合规检查的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **申报完整性三分类与人数核算正确** — 48名员工（全职23/兼职14/外援11）严格按7天去重提交天数归为完整提交33人(68.8%)、部分提交9人(18.8%)、未提交6人(12.5%)，且准确列出9名部分提交员工的漏报日期
2. **无效窗口IW-01~05判定与剔除完整正确** — 243条可用时段申报中检出16条无效窗口并全额剔除（IW-01=2、IW-02=4、IW-03=3、IW-04=4、IW-05=3），合法无重叠分拆时段（E-CD06 11-29两段）保留为有效窗口
3. **未提交不计覆盖与休假冲突屏蔽正确** — 6名未提交员工（含全职E-SH06、E-NY04）7天均计0覆盖；9名部分提交漏报日计0覆盖；强制屏蔽与附件04已批休假冲突的SUB-158(E-LA05 11-27)和SUB-220(E-NY07 11-27)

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

- 本地安装：`cp -r xpert-skills/7709037520256241444 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520256241444/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
