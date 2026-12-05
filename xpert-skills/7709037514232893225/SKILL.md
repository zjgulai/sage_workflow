---
name: xpert-7709037514232893225
description: " 触发：记录逆向履约成本、退货逆向履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514232893225"
  s2: "退货逆向履约工作流"
  s3: "记录逆向履约成本"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 记录逆向履约成本

> 二级工作流「退货逆向履约工作流」· 三级任务「记录逆向履约成本」· tid `7709037514232893225` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **退货成本归集范围与明细台账完整性** — 正确识别本归集期2026-03-01至2026-03-31共31天、5个退货渠道、7个品类、6类退货原因、4种处理结果，退货单共154张，逐单使用单号、渠道、品类、原因、处理结果、数量、单位成本、商品成本额、逆向物流费、质检工时、返修数量、…
2. **四项成本分类计价口径执行** — 正确执行四项成本计价：逆向物流费取台账登记值；质检工时成本=质检工时×32.00元/小时；折损成本按处理结果（报废→商品成本额全额、折价处理→商品成本额×35%、可售回架/返修回架→0）；返修成本=返修数量×18.00元/件；单票履约成本=…
3. **单票履约成本核算与高成本单票识别** — 正确计算每张退货单的单票履约成本（四项合计），输出单票均成本146.20元、中位数74.00元、最高2,243.07元、最低15.65元；单票成本>250.00元判高成本单票，共19张；恰=250.00元判正常。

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

- 本地安装：`cp -r xpert-skills/7709037514232893225 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514232893225/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
