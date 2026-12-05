---
name: xpert-7709037509585669930
description: " 触发：识别即时配送延误、即时配送调度监控工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509585669930"
  s2: "即时配送调度监控工作流"
  s3: "识别即时配送延误"
  experts: ["AGT-020", "AGT-019"]
  source: xpert-answer-pack
---
# 识别即时配送延误

> 二级工作流「即时配送调度监控工作流」· 三级任务「识别即时配送延误」· tid `7709037509585669930` · 隶属专家 AGT-020, AGT-019 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **暴雨延误专项监控范围与420单明细完整性** — 正确识别2026-03-14周六18:00-20:30下单窗口、6个上海高单量分区、420条订单，逐单使用订单号、分区编码、分区名称、门店、商品类型、商品类目、订单紧急度、订单金额、下单/承诺/分配/取货/签收时刻、订单状态、催单次数、取消…
2. **分区气象严重度W与分区主根因判定** — 按降雨/积水/管制评分计算气象严重度W=降雨评分+积水评分+管制评分（降雨：蓝1黄2橙3红4；积水：无0轻微1中度2严重3；管制：无0局部1全域2），W>=5判分区主根因=天气不可抗力，否则按出勤率<80%→拣货基准>=12分钟→绕行系数>…
3. **延误分钟、订单状态与腿长计算** — 逐单计算派单等待=分配时刻-下单时刻、取货腿=取货完成-分配时刻、配送腿=签收-取货完成、延误分钟=签收时刻-承诺送达时刻；识别已签收延误320单、取消17单、正常履约83单，延误=0与负值均不计延误。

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

- 本地安装：`cp -r xpert-skills/7709037509585669930 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509585669930/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
