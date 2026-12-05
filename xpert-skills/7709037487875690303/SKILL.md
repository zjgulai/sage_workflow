---
name: xpert-7709037487875690303
description: "平台活动运营工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖电商平台大促活动的报名资格筛选、资源排期、折扣管理、库存匹配与经营复盘的全生命周期管理，交付「可审计的平台活动报名名单与经营结论」。 触发：评估活动经营结果、平台活动运营工作流、平台活动运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487875690303"
  s2: "平台活动运营工作流"
  s3: "评估活动经营结果"
  experts: ["AGT-026", "AGT-032"]
  source: xpert-answer-pack
---
# 评估活动经营结果

> 二级工作流「平台活动运营工作流」· 三级任务「评估活动经营结果」· tid `7709037487875690303` · 隶属专家 AGT-026, AGT-032 · 状态 ready

## 技能说明

平台活动运营工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖电商平台大促活动的报名资格筛选、资源排期、折扣管理、库存匹配与经营复盘的全生命周期管理，交付「可审计的平台活动报名名单与经营结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **经营口径与净GMV核算完整正确** — 须界定活动期2026-11-01至11-15共15天、基线期活动前28天（2026-10-04至10-31）；净GMV=订单GMV−退款退货，订单GMV合计7,807,291.03元、退款退货563,326.23元、净GMV7,243,96…
2. **贡献利润与ROI测算正确** — 贡献利润=净GMV−商品成本−平台券−店铺券−平台补贴−广告消耗−达人佣金−仓配成本；贡献利润合计1,076,655.93元、综合贡献利润率14.86%；广告ROI11.84、投放ROI8.01口径正确
3. **分渠道经营拆解正确** — 天猫订单GMV2,578,010.66元/利润535,509.63元/利润率22.04%判优质渠道；京东2,042,767.11元/456,985.03元/23.55%判优质渠道；抖音3,186,513.26元/84,161.27元/2.9…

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

- 本地安装：`cp -r xpert-skills/7709037487875690303 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487875690303/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
