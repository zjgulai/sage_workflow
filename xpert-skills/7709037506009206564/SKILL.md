---
name: xpert-7709037506009206564
description: " 触发：发布商品页面、商品上架发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506009206564"
  s2: "商品上架发布工作流"
  s3: "发布商品页面"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 发布商品页面

> 二级工作流「商品上架发布工作流」· 三级任务「发布商品页面」· tid `7709037506009206564` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **发布核验范围与明细台账完整性** — 正确识别本次核验覆盖8个SKU、5个渠道（天猫/京东/抖音/微信私域/跨境独立站）、4个品类共36条页面发布记录，发布窗口2026-04-01至2026-04-30共30天，核验基准日2026-04-10；逐条使用记录号PG-0001至PG…
2. **六类发布要件判定口径执行** — 正确执行六项要件判定：标题要件=字数∈渠道闭区间且禁用词命中数=0且必含词命中数≥1；主图要件=张数≥渠道最少张数且单图≥800×800且格式∈{JPG,PNG}；详情要件=必含模块覆盖数=8；规格要件=已填数=必填数；资质要件=已提供数=…
3. **页面合规问题分级与最高严重度取值** — 按附件05口径将合规问题分为高危（医疗宣称类）、中危（绝对化用语、资质编号异常）、低危（价格标识、格式不规范、图片素材）三级；每条记录取问题明细中最高严重度作为记录级最高严重度；合规问题合计13条、分布于10条记录（高危1、中危5、低危4）…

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

- 本地安装：`cp -r xpert-skills/7709037506009206564 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506009206564/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
