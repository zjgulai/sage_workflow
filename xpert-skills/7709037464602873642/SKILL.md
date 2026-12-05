---
name: xpert-7709037464602873642
description: " 触发：提交市场进入审批、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464602873642"
  s2: "目标市场进入工作流"
  s3: "提交市场进入审批"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 提交市场进入审批

> 二级工作流「目标市场进入工作流」· 三级任务「提交市场进入审批」· tid `7709037464602873642` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审批口径与决议项正确** — 以附件04 DR-01/07为准：审批对象=墨西哥市场进入模式二选一（A渠道商联营/B直营）；决议项须含推荐模式、首年预算上限、保证金额度、应收额度、Gate节点、切换触发条款与授权边界；总授权=预算40+保证金15+应收20=75万美元（…
2. **两模式收入口径与GMV路径正确** — 模式A公司确认收入=终端GMV×68%（分销商扣率32%），三年GMV=160/300/420（合计880），净收入108.8/204/285.6；模式B确认收入=GMV全额，三年GMV=90/260/540（合计890）；A的Y1季度节奏…
3. **联营模式损益测算正确** — A边际贡献率=68-38-8-5=17%GMV（净收入率68-产品38-头程8-营销分担5）；固定费用=品牌支持12+派驻12=24万/年；一次性准入8万计Y1；EBIT=27.2-32/51-24/71.4-24=-4.8/27/47.4…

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

- 本地安装：`cp -r xpert-skills/7709037464602873642 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464602873642/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
