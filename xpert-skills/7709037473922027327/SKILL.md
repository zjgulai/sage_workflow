---
name: xpert-7709037473922027327
description: " 触发：识别商品缺货异常、商品可售率管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922027327"
  s2: "商品可售率管理工作流"
  s3: "识别商品缺货异常"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 识别商品缺货异常

> 二级工作流「商品可售率管理工作流」· 三级任务「识别商品缺货异常」· tid `7709037473922027327` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监测范围与日粒度台账完整性** — 正确识别2026-10-01~10-31共31天常规销售期、5渠道（天猫/京东/抖音/微信小程序/美团闪购）×36SKU=180个SKU×渠道监测对、5580条日粒度记录，逐日使用日期、渠道/SKU编码名称、期初可售、当日销量、期末锁定、到…
2. **六项缺货信号扫描与计量准确性** — 逐日正确判定缺货日（在售且期末可售≤0）、库存归零日（期末可售=0）、负库存日（期末可售<0）、有销量无可售日（销量>0且期末可售≤0）、需求突增日（销量>需求基线×2.0且≥3件），并按SKU×渠道统计缺货天数、负库存天数、归零天数、有销…
3. **五类缺货异常归因判定** — 对缺货天数>0或负库存>0的监测对按附件02优先级取首个命中项归因：系统超卖（缺货窗口内负库存）→库存同步延迟（缺货起始日前1天至结束日后1天内ERP侧有货的同步事件）→渠道库存被锁（缺货日锁定>0且总库存>0）→需求异常放大（缺货前3天至…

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

- 本地安装：`cp -r xpert-skills/7709037473922027327 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922027327/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
