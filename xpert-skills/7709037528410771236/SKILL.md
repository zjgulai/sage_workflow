---
name: xpert-7709037528410771236
description: " 触发：识别跨境清关异常、国际履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528410771236"
  s2: "国际履约工作流"
  s3: "识别跨境清关异常"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 识别跨境清关异常

> 二级工作流「国际履约工作流」· 三级任务「识别跨境清关异常」· tid `7709037528410771236` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **拒收口径与清关终态三态判定** — 正确识别108条清关异常候选记录并按清关终态分区：已拒收90条进入拒收口径、已放行12条按误报剔除、查验中6条按报告日2026-10-15快照暂不计入；三态合计=108条，已放行与查验中记录退运成本五要素全为0。
2. **异常分级判定与恰压线处理** — 按申报货值USD对90条已拒收记录分级：>2000.00USD判重大异常、>600.00USD且≤2000.00USD判一般异常、≤600.00USD判轻微异常；恰=阈值按低档——RJ-0097恰=2000.00USD判一般异常、RJ-01…
3. **目的国拒收率测算与国家判定** — 按6个目的国分别计算拒收率=已拒收笔数÷发货笔数（分母取附件04发货台账）、货值拒收率=拒收货值÷发货货值，保留6位小数；>0.30%判高拒收率国家、>0.20%且≤0.30%判关注国家、≤0.20%判正常——澳大利亚0.372100%、加…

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

- 本地安装：`cp -r xpert-skills/7709037528410771236 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528410771236/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
