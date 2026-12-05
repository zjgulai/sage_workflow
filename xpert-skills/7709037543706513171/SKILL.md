---
name: xpert-7709037543706513171
description: "平台活动运营工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖电商平台大促活动的报名资格筛选、资源排期、折扣管理、库存匹配与经营复盘的全生命周期管理，交付「可审计的平台活动报名名单与经营结论」。 触发：评估活动经营结果、平台活动运营工作流、平台活动运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037543706513171"
  s2: "平台活动运营工作流"
  s3: "评估活动经营结果"
  experts: ["AGT-026", "AGT-032"]
  source: xpert-answer-pack
---
# 评估活动经营结果

> 二级工作流「平台活动运营工作流」· 三级任务「评估活动经营结果」· tid `7709037543706513171` · 隶属专家 AGT-026, AGT-032 · 状态 ready

## 技能说明

平台活动运营工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖电商平台大促活动的报名资格筛选、资源排期、折扣管理、库存匹配与经营复盘的全生命周期管理，交付「可审计的平台活动报名名单与经营结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估口径与基线建立完整正确** — 活动期=2026-10-01至10-20共20天；基线期=各SKU上市日（2026-09-05至09-20）至2026-09-30首尾日计入，12个SKU基线天数11~26天不等；净GMV=订单GMV−退款GMV，新客=抖音店铺首单买家，新…
2. **净GMV与退款口径核算正确** — 12SKU×3阵地=36行经营矩阵全覆盖：订单GMV合计2,642,634.57元、退款GMV 147,634.57元、净GMV 2,495,000.00元；新客GMV 1,201,758.24元、新客退款GMV 66,758.24元、新客…
3. **贡献利润与ROI测算正确** — 货品成本=净GMV×SKU货品成本率逐格ROUND_HALF_UP保留2位，合计1,140,500.00元；拉新投入=达人分佣356,727.25元+千川广告600,000.00元+样品成本137,500.00元+平台补贴187,000.0…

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

- 本地安装：`cp -r xpert-skills/7709037543706513171 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037543706513171/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
