---
name: xpert-7709037446717214500
description: " 触发：采集目标市场价格、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717214500"
  s2: "跨境价格与汇率工作流"
  s3: "采集目标市场价格"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 采集目标市场价格

> 二级工作流「跨境价格与汇率工作流」· 三级任务「采集目标市场价格」· tid `7709037446717214500` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **采价口径与时间税制边界准确** — 明确基准日2025-11-10、有效窗口2025-11-03~2025-11-10（≤7天），纯USD价外销售税前日常价口径，不做VAT剔除且不含黑五大促脉冲价
2. **四层价格拆解与叠加顺序正确** — 完整执行L1划线原价→L2公开Sale价→L3先扣Coupon（直减或百分比）再乘(1-S&S订阅率)得净商品价→L4净商品价<免邮门槛（Amazon/Target/Walmart $35，TikTok $30）加标准运费（$6.99/$5…
3. **包装规格标准单位折算准确** — 按真实到手整包总价÷采集包装装量×折算基数换算标准单位价（$/片、$/100抽、$/只、$/套、$/100ml、$/100粒）并反推折算我方标准规格参考价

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

- 本地安装：`cp -r xpert-skills/7709037446717214500 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717214500/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
