---
name: xpert-7709037508731359017
description: " 触发：匹配交易处置规则、交易反欺诈工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037508731359017"
  s2: "交易反欺诈工作流"
  s3: "匹配交易处置规则"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 匹配交易处置规则

> 二级工作流「交易反欺诈工作流」· 三级任务「匹配交易处置规则」· tid `7709037508731359017` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则命中判定覆盖完整** — 对24笔交易逐笔执行DL-01~13共13条规则判定（24×13=312项），输出全部41条规则命中记录；名单类按buyer_id匹配附件03四类名单，字段类按附件02交易与买家画像判定
2. **触发条件边界判定正确** — 开闭区间按规则原文：近24h订单≥5触发（恰5触发TX-009/017/024、恰4不触发TX-010）、退款率>20%触发（恰20.0%不触发TX-010）、注册<7天触发（恰7天不触发TX-021）、金额≥阈值触发、深夜批量须0-6点且…
3. **多规则命中合成正确** — 剔除豁免后按严厉度序合成：拦截5>延迟结算4>人工复核3>限额2>观察1；TX-006五规则（DL-10拦截+DL-04复核+DL-09复核+DL-05限额+DL-11限额）→拦截；TX-005复核+限额→人工复核；TX-023双观察→观察…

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

- 本地安装：`cp -r xpert-skills/7709037508731359017 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037508731359017/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
