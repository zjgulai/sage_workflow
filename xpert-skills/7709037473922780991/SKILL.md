---
name: xpert-7709037473922780991
description: "经销商经营工作流是「渠道与经销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经销商招募、协议签约、进销存监控、返利核算与网络优化的全周期经营管理。 触发：监控经销商进销存、经销商经营工作流、渠道经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922780991"
  s2: "经销商经营工作流"
  s3: "监控经销商进销存"
  experts: ["AGT-025"]
  source: xpert-answer-pack
---
# 监控经销商进销存

> 二级工作流「经销商经营工作流」· 三级任务「监控经销商进销存」· tid `7709037473922780991` · 隶属专家 AGT-025 · 状态 ready

## 技能说明

经销商经营工作流是「渠道与经销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经销商招募、协议签约、进销存监控、返利核算与网络优化的全周期经营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控窗口与六流口径建立完整且正确** — 监控窗口须为2026-11-01至2026-11-30共30天日粒度，覆盖8家重点经销商×15个年货节SKU共120对；六流口径（公司压货发货、签收、分销出库、终端动销、调拨净额、期末库存/在途）与金额口径（含税供货价）须与附件01一致，断…
2. **经销商×SKU窗口期复算完整且勾稽正确** — 120对经销商×SKU须完成窗口期发货/签收/分销/动销/调拨汇总与期末库存、期末在途推算；期末库存=期初+签收+调拨-分销-动销、期末在途=期初在途+发货-签收逐对勾稽；并计算日均出库、可销天数、周转天数、呆滞量、临期风险量、断货率
3. **三源口径统一与差异处理闭合** — 8经销商×5监控周须输出三源对账（ERP发货额、日报进货额、统一确认进货额、平台流水销售额、日报销售额、口径调整净额、统一确认销售额），并依据75条差异处理记录对销售与进货口径分别调整；平台流水与日报按订单号去重，调整后差异=0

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

- 本地安装：`cp -r xpert-skills/7709037473922780991 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922780991/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
