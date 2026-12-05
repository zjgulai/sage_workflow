---
name: xpert-7709037528410345252
description: " 触发：发布商品页面、商品上架发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528410345252"
  s2: "商品上架发布工作流"
  s3: "发布商品页面"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 发布商品页面

> 二级工作流「商品上架发布工作流」· 三级任务「发布商品页面」· tid `7709037528410345252` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **页面变更核算范围与明细台账完整性** — 正确识别本核算期2026-02-01至2026-03-31共59天（联动基准日2026-04-05）、12个商品、4个渠道、20个商品页面（在售16、已下架4）、5类变更、96条变更申请、91条页面版本记录、4起下架事件，逐条使用变更单号、…
2. **变动幅度计算与应审批级别核定** — 按变更对象计算变动幅度=|变更后值-变更前值|÷变更前值并保留6位小数；价格调整>30%判总监、>15%且≤30%判复核、≤15%判标准；库存同步调整>50%判复核、≤50%判标准；恰等于阈值按低档判定；详情/主图/规格内容类变更标准审批；…
3. **变更异常四要素判定** — 按规范判定四类异常：应审批级别高于实际审批级别判审批级别不足、内容类变更自检未过且已生效判合规未过仍生效、页面下架后仍有已生效变更判下架后变更仍生效、价格≤0或库存<0判变更后值非法；逐条计异常项数、写明异常说明；审核中/驳回/撤销的自检未…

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

- 本地安装：`cp -r xpert-skills/7709037528410345252 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528410345252/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
