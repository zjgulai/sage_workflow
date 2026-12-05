---
name: xpert-7709037511326109494
description: " 触发：匹配履约异常规则、订单履约监控工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511326109494"
  s2: "订单履约监控工作流"
  s3: "匹配履约异常规则"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 匹配履约异常规则

> 二级工作流「订单履约监控工作流」· 三级任务「匹配履约异常规则」· tid `7709037511326109494` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与订单台账完整性** — 正确识别本匹配期2026-01-01至2026-03-16共75天（核查基准日2026-03-20）、144笔履约订单、16条异常规则（时效/状态/金额/次数四类各4条），逐条使用订单号、下单时间、承诺时效、揽收/签收时间、履约状态、订单金…
2. **规则库口径与派生指标执行** — 正确执行16条规则的命中条件与边界口径，并复算7项派生指标：揽收时效小时（已揽收=揽收-下单，未揽收非取消单=下单至基准日，已取消计0）、签收时效小时、履约总时长小时（下单至基准日2026-03-20）、派送时长小时（签收-揽收）、同地址订…
3. **逐条规则命中判定与多级匹配** — 对144笔订单逐条输出16条规则的0/1命中标记：时效类按签收/揽收/履约总/派送时长阈值（严格大于才命中），状态类按履约状态精确匹配与退款关系，金额类按订单金额/退款占比/件数组合（MO-02占比>0.30严格大于），次数类按同地址≥5/…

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

- 本地安装：`cp -r xpert-skills/7709037511326109494 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511326109494/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
