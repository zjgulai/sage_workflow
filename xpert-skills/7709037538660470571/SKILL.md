---
name: xpert-7709037538660470571
description: " 触发：跟踪商家任务完成、商家分层经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538660470571"
  s2: "商家分层经营工作流"
  s3: "跟踪商家任务完成"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 跟踪商家任务完成

> 二级工作流「商家分层经营工作流」· 三级任务「跟踪商家任务完成」· tid `7709037538660470571` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **五阶段状态机推导准确** — 依据附件02最新轮次与附件03核验流水正确判定28项任务现态：闭环通过12项（T01~T08,T12,T17,T18,T25，含T04第1轮打回后第2轮通过）、初审通过待复检4项（T15,T20,T23,T28）、复检打回重改4项（T14,…
2. **倒计时与有效缓冲复算准确** — 以2025-12-06 18:00为锚点精准复算28项任务 rem_h（支持负小时逾期：T13=-8.0h、T16=-6.0h、T23=-2.0h）及距双12锁仓48.0h；正确套用各阶段最小闭环耗时（18/12/8/16/0h）算得 bu…
3. **L1/L2/L3分级与边界判定准确** — 严格按 REC-03/04/05 判定28项任务风控等级：已闭环12项、正常推进3项（T15,T20,T28）、L1紧急督办3项（T11=+12.0h上界、T26=0.0h下界、T27=+8.0h）、L2限流移出预热池5项（T19,T21,…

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

- 本地安装：`cp -r xpert-skills/7709037538660470571 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538660470571/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
