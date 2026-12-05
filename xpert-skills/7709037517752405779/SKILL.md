---
name: xpert-7709037517752405779
description: "销售与运营计划工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖需求预测接收、供给能力归集、供需平衡测算、缺口补货建议与计划汇总输出的完整S&OP链路。 触发：汇总供应能力计划、销售与运营计划工作流、供应链计划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517752405779"
  s2: "销售与运营计划工作流"
  s3: "汇总供应能力计划"
  experts: ["AGT-016", "AGT-025"]
  source: xpert-answer-pack
---
# 汇总供应能力计划

> 二级工作流「销售与运营计划工作流」· 三级任务「汇总供应能力计划」· tid `7709037517752405779` · 隶属专家 AGT-016, AGT-025 · 状态 ready

## 技能说明

销售与运营计划工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖需求预测接收、供给能力归集、供需平衡测算、缺口补货建议与计划汇总输出的完整S&OP链路。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **常规月度S&OP场景边界与核算口径正确** — 必须识别本题为常规月度全SKU供应能力汇总：12个常规SKU、2026-12~2027-02三个自然月、月度独立核算且不结转上月结余；不得引入H1新品铺货上限、春节停工或半年度专项口径
2. **分SKU三渠道供应能力归集完整准确** — 36个SKU×月度单元格均须归集自有产能上限、外协产能上限、采购渠道月度上限；确定产能上限必须等于自有+外协，采购上限只用于后续MOQ补货，不得提前计入确定产能
3. **月度滚动供需核算逐格正确** — 逐格计算需求、确定产能、产能层缺口、采购计划量、可供能力、覆盖率、残余缺口、MOQ冗余、自有产能需求和采购金额；各月独立，不得用上月盈余抵本月缺口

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

- 本地安装：`cp -r xpert-skills/7709037517752405779 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517752405779/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
