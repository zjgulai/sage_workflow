---
name: xpert-7709037519274266404
description: " 触发：配置商品促销价格、促销与折扣管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274266404"
  s2: "促销与折扣管理工作流"
  s3: "配置商品促销价格"
  experts: ["AGT-026"]
  source: xpert-answer-pack
---
# 配置商品促销价格

> 二级工作流「促销与折扣管理工作流」· 三级任务「配置商品促销价格」· tid `7709037519274266404` · 隶属专家 AGT-026 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **促销价格配置范围与明细完整性** — 正确识别2027年货节2027-01-15至2027-02-05共22天、36个SKU、4个渠道（天猫/京东/抖音/小程序）、6个品类，144个SKU×渠道配置格逐格列示SKU编码、名称、品类、规格、渠道与各项价格判定，无遗漏、无重复、无串…
2. **活动价与多价格类型计算口径** — 正确执行活动价=日常价×(1-有效折扣率)，有效折扣率=促销折扣基准×渠道系数×库存档位系数且封顶30%；档位系数按本渠道库存≥800件1.08、≥300件1.03、其余0.97；会员价/直播间专享价/限时秒杀价按各渠道折扣率对活动价ROU…
3. **券后实收与四项抵扣口径** — 券后实收=活动价-店铺券抵扣-平台券抵扣-满减分摊抵扣-赠品折算抵扣；店铺券达门槛抵面值、平台券达门槛按MIN(活动价×比例,封顶)、满减与赠品达门槛分别计分摊额与折算额，未达门槛计0。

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

- 本地安装：`cp -r xpert-skills/7709037519274266404 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274266404/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
