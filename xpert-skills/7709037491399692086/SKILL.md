---
name: xpert-7709037491399692086
description: " 触发：汇总渠道需求计划、销售与运营计划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399692086"
  s2: "销售与运营计划工作流"
  s3: "汇总渠道需求计划"
  experts: ["AGT-016", "AGT-025"]
  source: xpert-answer-pack
---
# 汇总渠道需求计划

> 二级工作流「销售与运营计划工作流」· 三级任务「汇总渠道需求计划」· tid `7709037491399692086` · 隶属专家 AGT-016, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **大促专项范围与明细台账完整性** — 正确识别本专项覆盖2026年618大促与双11大促两个窗口、5个渠道、14个SKU（11个单品+3个节庆组合装）、2个大促、140行需求明细；逐行使用渠道、SKU、大促、预热/大促/返场三阶段需求量与合计需求量建立索引，无遗漏、无重复、无串…
2. **需求金额口径与三阶段拆分闭合** — 正确执行需求金额=需求量×标准售价（Decimal+ROUND_HALF_UP保留2位）；逐行核验合计需求量=预热期+大促期+返场期，三阶段金额合计与合计金额勾稽；全盘需求金额19,551,628.80元，预热4,405,959.00元、大…
3. **分渠道需求峰值预测** — 按5渠道×2大促输出预热/大促/返场/合计金额、峰值集中系数、峰值日预测金额、峰值日占比与峰值判定；全盘峰值日预测金额1,488,262.67元，618大促579,275.51元、双11大促908,987.16元，峰值集中组合6个。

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

- 本地安装：`cp -r xpert-skills/7709037491399692086 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399692086/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
