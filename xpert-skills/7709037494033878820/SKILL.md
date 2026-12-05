---
name: xpert-7709037494033878820
description: " 触发：计算商品库存周转、库存健康与清理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494033878820"
  s2: "库存健康与清理工作流"
  s3: "计算商品库存周转"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 计算商品库存周转

> 二级工作流「库存健康与清理工作流」· 三级任务「计算商品库存周转」· tid `7709037494033878820` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **库存周转核算范围与明细台账完整性** — 正确识别本核算期2026-10-01至2026-10-31共31天、4个中心仓（华东/华南/西南/华北）、6个品类、216个核心SKU，SKU×仓库×品类核算格共864格，逐条使用仓库编码、SKU编码、品类、月初/采购/销售出库/退货/调拨…
2. **可售口径与不可售库存剔除执行** — 正确执行可售口径：可售月末库存=月末总盘-在途-锁定-残损=账面月末-锁定-残损；平均可售库存成本=(月初库存+可售月末库存)/2×单位成本；在途/锁定/残损三类不可售库存不进入周转分母，但在月末总盘与不可售占比指标中单独列示；月末总盘81…
3. **周转指标体系计算口径执行** — 正确计算五类周转指标：周转次数=销售成本÷平均可售库存成本保留4位小数（分母=0记0）；周转天数=31÷周转次数保留2位（周转=0记—）；月末可售覆盖天数=可售月末件×31÷净销量保留2位（净销量=0记—）；滞销天数=2026-10-31-…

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

- 本地安装：`cp -r xpert-skills/7709037494033878820 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494033878820/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
