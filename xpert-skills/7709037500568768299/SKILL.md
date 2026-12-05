---
name: xpert-7709037500568768299
description: " 触发：计算商品库存周转、库存健康与清理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500568768299"
  s2: "库存健康与清理工作流"
  s3: "计算商品库存周转"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 计算商品库存周转

> 二级工作流「库存健康与清理工作流」· 三级任务「计算商品库存周转」· tid `7709037500568768299` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **测算范围与日粒度台账完整性** — 正确识别本测算期2026-11-01至2026-11-30共30天（含首尾）、8家即时配送门店、30个高频应急SKU、6个品类，日粒度测算格数=8×30×30=7,200格；逐格列示门店编码、SKU编码、品类、日期、开业可售库存、峰值时段占…
2. **可售库存口径与期末推算勾稽** — 正确执行可售库存口径：期末可售库存=期初可售库存+调入量+取消回补-线上订单扣减-POS销售-调出量-临期下架量；期初=上一日期末、首日=开业可售库存；当日动销量=线上订单扣减+POS销售-取消回补；全部7,200格期末可售库存>=0；24…
3. **周转天数与日周转次数测算口径** — 按门店×SKU汇总月动销量与月均可售库存（=(全部日期期初合计+期末合计)÷60，即逐日(期初+期末)/2的平均），周转天数=月均可售库存×30÷月动销量、日周转次数=日均动销量÷月均可售库存；全店加权周转天数=20.1556天、日周转次数…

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

- 本地安装：`cp -r xpert-skills/7709037500568768299 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500568768299/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
