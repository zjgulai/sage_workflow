---
name: xpert-7709037434088394538
description: " 触发：监控跨境物流节点、国际履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037434088394538"
  s2: "国际履约工作流"
  s3: "监控跨境物流节点"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 监控跨境物流节点

> 二级工作流「国际履约工作流」· 三级任务「监控跨境物流节点」· tid `7709037434088394538` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与节点事件台账完整性** — 正确识别监控基准2026-12-03 12:00、6条专线、72票运单、13个目的国、7个类目、5个链路节点，节点事件共270条，逐条使用事件号、运单号、节点序号/编码、到达/离开时间、SLA小时与轨迹说明建立索引，无遗漏、无重复、无串项。
2. **节点停留时长与超时判定执行** — 逐条计算停留小时：已完成节点=（实际离开-实际到达）×24h，在途节点=（基准时刻-实际到达）×24h，保留2位小数；停留>SLA判超时，恰=SLA判正常；超时事件36条、超时率13.3333%。
3. **节点维度超时率分级判定** — 按5个链路节点汇总事件数/停留/超时率并分级：目的国清关IMP_CUS超时率29.7872%与派送DLV21.6216%判高风险节点（>20%），出口清关EXP_CUS10.7692%判关注节点（>10%），揽收PICK与干线MAIN判正常…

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

- 本地安装：`cp -r xpert-skills/7709037434088394538 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037434088394538/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
