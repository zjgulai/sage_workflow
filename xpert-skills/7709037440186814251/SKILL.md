---
name: xpert-7709037440186814251
description: " 触发：监控新客激活漏斗、拉新与激活工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037440186814251"
  s2: "拉新与激活工作流"
  s3: "监控新客激活漏斗"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 监控新客激活漏斗

> 二级工作流「拉新与激活工作流」· 三级任务「监控新客激活漏斗」· tid `7709037440186814251` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **漏斗口径与勾稽正确** — 确认LN-01~07七级漏斗（曝光→访问→注册→新手任务→加购→下单→支付激活）与MN-01~10口径；激活=首单支付成功、72h退款计质量不回冲；窗口曝光13,151,067→访问681,684→注册92,278→支付激活16,254，注…
2. **渠道质量分级计算正确** — 按GL-01~10六维加权（act30/aov10/rep20/ref15/cac15/attr10）计算8渠道得分；GL-02~07锚点分段线性；GL-06 CAC上限¥134.68=LTV¥336.70÷2.5；CH07自然流量CAC不…
3. **分级结论与处置建议合理** — 给出S3/A2/B1/C1/D1分布及逐渠道处置：S/A级（微信/自然/门店/小红书/天猫）预算倾斜、B级京东观察、C级达人整改佣金与退款、D级抖音暂停加码优先修复落地页与素材；并与大促前基线对照指出CH02量升质降（激活率11.3%vs基…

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

- 本地安装：`cp -r xpert-skills/7709037440186814251 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037440186814251/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
