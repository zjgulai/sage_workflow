---
name: xpert-7709037451485974326
description: "商家清退工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核验、未结订单识别、待结款项测算与清退执行的全链路质量门禁。 触发：核验商家清退条件、商家清退工作流、平台清退专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451485974326"
  s2: "商家清退工作流"
  s3: "核验商家清退条件"
  experts: ["AGT-024", "AGT-027"]
  source: xpert-answer-pack
---
# 核验商家清退条件

> 二级工作流「商家清退工作流」· 三级任务「核验商家清退条件」· tid `7709037451485974326` · 隶属专家 AGT-024, AGT-027 · 状态 ready

## 技能说明

商家清退工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核验、未结订单识别、待结款项测算与清退执行的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **六要件逐项核验完整且口径正确** — 20家均须完成C1~C6判定，共120项；通过111项、未通过9项；不得跳过任一要件或用总分替代逐项判定
2. **多源证据交叉判定正确** — 休眠台账、违规台账、主体资料和资金台账须交叉复算；29条违规案例中25条有效计入、2条状态排除、2条窗口外排除
3. **休眠与违规触发复算正确** — 休眠天数=冻结日-最近经营日；16家≥180天，最小88、最大390、均值239.35；有效违规积分≥12或严重违规触发强制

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

- 本地安装：`cp -r xpert-skills/7709037451485974326 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451485974326/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
