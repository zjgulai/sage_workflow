---
name: xpert-7709037543706611475
description: " 触发：编排店铺商品模块、店铺页面运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037543706611475"
  s2: "店铺页面运营工作流"
  s3: "编排店铺商品模块"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 编排店铺商品模块

> 二级工作流「店铺页面运营工作流」· 三级任务「编排店铺商品模块」· tid `7709037543706611475` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **页面楼层与模块清单完整** — 覆盖附件01全部10个楼层（F01~F10），区分商品模块4个与非商品楼层6个；每层给出类型、移动/PC呈现、转化目标、移动端优先约束；商品模块坑位口径为移动54坑/PC90坑
2. **商品坑位规则正确** — 4个商品模块固定/算法/广告坑位拆分正确：F04固定3/5+算法9/15、F05钉位1/2+算法5/8、F06自然27/45+广告3/5、F07固定4/6+算法2/4；钉位名单12个SKU（F04五个移动取前3、F05一个、F07六个移动取…
3. **商品池勾稽正确** — 自营200 SKU=初生守护52+日夜护航58+云感轻薄48+海外臻选42；日均动销5,400件、可售库存45,000件、加权均价198.86元；尺码段NB20/S28/M44/L48/XL38/XXL22、价格带<150元42/150-1…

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

- 本地安装：`cp -r xpert-skills/7709037543706611475 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037543706611475/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
