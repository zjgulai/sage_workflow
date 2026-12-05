---
name: xpert-7709037491399970614
description: " 触发：识别商品缺货异常、商品可售率管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399970614"
  s2: "商品可售率管理工作流"
  s3: "识别商品缺货异常"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 识别商品缺货异常

> 二级工作流「商品可售率管理工作流」· 三级任务「识别商品缺货异常」· tid `7709037491399970614` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **缺货异常监控范围与小时快照完整性** — 正确识别2026-12-01~12-10预热期、每日20/21/22/23四个峰值小时、62个SKU×渠道监控对（24SKU×3渠道覆盖矩阵）与3个履约仓，逐小时使用快照编号、日期、小时、SKU/品类/渠道/仓库编码名称、期初可售、本小时销…
2. **小时级期末可售勾稽与缺货标记口径** — 逐行复算期末可售推算=期初可售-本小时销量-(直播锁定期末-期初)-(活动预留期末-期初)-(预售占用期末-期初)-调拨出库+调拨到货，并与OMS期末可售比对勾稽差=0；缺货标记=期末可售<0（恰=0不标记）。
3. **五类缺货异常识别覆盖与命中完整性** — 按附件02口径归集五类异常：ACT活动库存预留不足8条、LIV直播秒杀超卖6条、QUE渠道配额挤压9条、TRF仓间调拨滞后6条、FCST高峰需求预测偏差19条，合计48条，每条含SKU/渠道/仓库/类型/命中依据/涉及数量/金额/首次命中时…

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

- 本地安装：`cp -r xpert-skills/7709037491399970614 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399970614/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
