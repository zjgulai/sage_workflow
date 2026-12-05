---
name: xpert-7709037497003740971
description: " 触发：配置商品价格库存、商品上架发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497003740971"
  s2: "商品上架发布工作流"
  s3: "配置商品价格库存"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 配置商品价格库存

> 二级工作流「商品上架发布工作流」· 三级任务「配置商品价格库存」· tid `7709037497003740971` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **大促价格库存配置范围与单元格口径** — 正确识别2027年618（2027-06-18至2027-06-20共3天）与双11（2027-11-11至2027-11-15共5天）两个大促、48个在售SKU×2活动=96个配置单元格、7个商品品类；逐单元格建立SKU×活动索引，无遗漏…
2. **MAP底价/折扣上限/毛利下限三重价格校验** — 逐格执行拟定促销价≥MAP底价、折扣率=（常态售价-拟定促销价）÷常态售价≤35%、促销毛利率=（拟定促销价-成本价）÷拟定促销价≥15%；比率指标ROUND_HALF_UP保留6位小数后与阈值比较；恰压线判合规；价格综合判定执行三票否决。
3. **促销隔离库存与库存深度达标配置** — 逐格核对促销隔离库存件与日均预计销量件，库存深度=促销隔离库存÷日均预计销量保留2位小数，≥促销期天数×1.5判深度达标（618达标线4.50天、双11达标线7.50天）；恰=达标线判深度达标。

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

- 本地安装：`cp -r xpert-skills/7709037497003740971 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497003740971/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
