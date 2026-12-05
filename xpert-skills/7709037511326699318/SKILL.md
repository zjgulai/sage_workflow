---
name: xpert-7709037511326699318
description: " 触发：监控商品组合健康度、商品组合规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511326699318"
  s2: "商品组合规划工作流"
  s3: "监控商品组合健康度"
  experts: ["AGT-008", "AGT-026"]
  source: xpert-answer-pack
---
# 监控商品组合健康度

> 二级工作流「商品组合规划工作流」· 三级任务「监控商品组合健康度」· tid `7709037511326699318` · 隶属专家 AGT-008, AGT-026 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与台账完整性** — 正确识别监控期2026-12-01至12-12共12天、3个阵地（直播间/短视频/商城）、32个活动SKU、5类角色（引流6/主推10/利润8/形象4/清仓4），SKU日356个、监控明细676行、31字段台账逐条索引，无遗漏、无重复、无串…
2. **明细金额勾稽与舍入口径执行** — 逐条复核676行明细的GMV=ROUND(订单×到手价,2)、佣金=ROUND(GMV×佣金率,2)、券后毛利=ROUND(GMV×毛利率,2)、净毛利=券后毛利-佣金-千川消耗、点击转化率=订单÷点击、净毛利率=净毛利÷GMV，全部ROU…
3. **SKU日库存监控与判定** — 按SKU日层做库存监控：期初库存滚动=期初-前一日消耗，期末=期初-当日消耗合计（SKU共享库存池跨阵地合并消耗）；覆盖天数=ROUND(期末÷目标日均,1)；期末≤0判缺货、期末<日均×安全天数判预警、恰=安全天数判正常；SKU-1022…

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

- 本地安装：`cp -r xpert-skills/7709037511326699318 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511326699318/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
