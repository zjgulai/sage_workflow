---
name: xpert-7709037488292548406
description: "店铺经营计划工作流是「渠道与店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖店铺销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营管理。 触发：复盘店铺目标差异、店铺经营计划工作流、店铺运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488292548406"
  s2: "店铺经营计划工作流"
  s3: "复盘店铺目标差异"
  experts: ["AGT-021", "AGT-001"]
  source: xpert-answer-pack
---
# 复盘店铺目标差异

> 二级工作流「店铺经营计划工作流」· 三级任务「复盘店铺目标差异」· tid `7709037488292548406` · 隶属专家 AGT-021, AGT-001 · 状态 ready

## 技能说明

店铺经营计划工作流是「渠道与店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖店铺销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **复盘口径与总盘判断正确** — 明确支付GMV不扣退款、订单为支付订单、CVR=支付订单/UV、AOV=支付GMV/支付订单；总盘目标3,931,840.00元、实际3,433,600.00元、差异-498,240.00元、差异率-12.7%；UV -4.2%、订单-10…
2. **渠道达标分级正确** — 5渠道GMV差异率与分级全部正确：天猫-19.2%显著未达、京东-7.5%轻微未达、抖音-20.5%显著未达、小程序+16.8%超额达成、门店O2O-14.6%轻微未达；总盘-12.7%为轻微未达但结构显著分化
3. **GMV三因素链式分解正确** — 按FD-003逐渠道使用流量贡献=(实际UV-目标UV)×目标CVR×目标AOV、转化贡献=实际UV×(实际CVR-目标CVR)×目标AOV、客单贡献=实际UV×实际CVR×(实际AOV-目标AOV)；每项合计与渠道GMV差异闭合；渠道加总…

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

- 本地安装：`cp -r xpert-skills/7709037488292548406 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488292548406/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
