---
name: xpert-7709037549218123574
description: "搜索与站内流量运营工作流是「站内流量与广告增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖广告搜索词报告的分类、效率归因、否定词管理与关键词新增的全链路质量门禁。 触发：分析商品搜索词、搜索与站内流量运营工作流、广告投放专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037549218123574"
  s2: "搜索与站内流量运营工作流"
  s3: "分析商品搜索词"
  experts: ["AGT-022", "AGT-032"]
  source: xpert-answer-pack
---
# 分析商品搜索词

> 二级工作流「搜索与站内流量运营工作流」· 三级任务「分析商品搜索词」· tid `7709037549218123574` · 隶属专家 AGT-022, AGT-032 · 状态 ready

## 技能说明

搜索与站内流量运营工作流是「站内流量与广告增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖广告搜索词报告的分类、效率归因、否定词管理与关键词新增的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **搜索词报告结构化解析完整** — 58个搜索词全部解析并保留ID/原文/归因活动/命中关键词/匹配类型/五项指标；不得抽样或漏词
2. **词典优先级链与多级判定正确** — 按无效>品牌>竞品>品类顺序、组内取词典序首个子串命中；品牌词叠加品类命中标品牌+品类；词典命中56+未命中2=58
3. **效率指标重算口径正确** — CTR=点击/曝光、CPC=花费/点击(4位)、CVR=订单/点击、ACOS=花费/销售额；除零用MAX(分母,1)，销售额=0时ACOS记—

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

- 本地安装：`cp -r xpert-skills/7709037549218123574 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037549218123574/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
