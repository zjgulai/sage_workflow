---
name: xpert-7709037534777036585
description: " 触发：划分客户价值层级、客户分层与画像工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534777036585"
  s2: "客户分层与画像工作流"
  s3: "划分客户价值层级"
  experts: ["AGT-034", "AGT-006"]
  source: xpert-answer-pack
---
# 划分客户价值层级

> 二级工作流「客户分层与画像工作流」· 三级任务「划分客户价值层级」· tid `7709037534777036585` · 隶属专家 AGT-034, AGT-006 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **有效订单口径与统计窗口正确** — 明确剔除已取消86笔/已退款99笔/基准日当日6笔，有效订单=已完成且下单日期∈[2024-11-01,2025-11-01)共6,938笔；会员范围=名册1,200名
2. **RFM三维分档与贴线归上规则正确** — R按≤30/31~60/61~90/91~180/>180分5~1；F按≥12/8~11/5~7/3~4/1~2分5~1；M按≥8000/4000~7999.99/2000~3999.99/800~1999.99/<800分5~1；恰落阈值…
3. **归上与归下判例裁定完整且量化正确** — EDGE-04 M=3999.99→M分3综合分3.00银卡（归下），与EDGE-05 M=4000.00→4综合分3.40金卡（归上）仅差0.01元跨层；EDGE-09综合分1.80→普通（归上）；EDGE-10综合分1.70→沉睡（归下…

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

- 本地安装：`cp -r xpert-skills/7709037534777036585 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534777036585/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
