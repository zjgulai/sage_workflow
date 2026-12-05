---
name: xpert-7709037500567834411
description: " 触发：提交经营预算审批、年度预算与滚动预测工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500567834411"
  s2: "年度预算与滚动预测工作流"
  s3: "提交经营预算审批"
  experts: ["AGT-041"]
  source: xpert-answer-pack
---
# 提交经营预算审批

> 二级工作流「年度预算与滚动预测工作流」· 三级任务「提交经营预算审批」· tid `7709037500567834411` · 隶属专家 AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **提交范围与版本口径识别** — 正确识别本次审批提交版本FY2027-BUD-V2.0、预算年度2027、6个提交部门（财务/渠道运营/商品/供应链/营销/客服）、5渠道×6品类矩阵粒度与72项必交口径（每部门12项），不混入滚动预测或其他版本口径。
2. **缺失项与版本一致性核对** — 逐项核对72行提交明细，正确得出：有效提交58项、缺失2项（客服部R11风险预案、营销中心R10敏感性分析）、版本不符12项（供应链部全部误用V1.1），并在缺失项清单中点名。
3. **分渠道分品类预算勾稽** — 按30格矩阵实算：每格毛利额=GMV×商品毛利率（ROUND_HALF_UP 2位）；渠道行合计=渠道GMV目标（合计{fmt_amt(TOTAL_GMV)}元）、品类列合计=分品类预算、全公司合计三层勾稽差=0.00元。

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

- 本地安装：`cp -r xpert-skills/7709037500567834411 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500567834411/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
