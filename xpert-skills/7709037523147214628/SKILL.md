---
name: xpert-7709037523147214628
description: "搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。 触发：分析商品搜索词、搜索与站内流量运营工作流、SEO运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523147214628"
  s2: "搜索与站内流量运营工作流"
  s3: "分析商品搜索词"
  experts: ["AGT-022", "AGT-032"]
  source: xpert-answer-pack
---
# 分析商品搜索词

> 二级工作流「搜索与站内流量运营工作流」· 三级任务「分析商品搜索词」· tid `7709037523147214628` · 隶属专家 AGT-022, AGT-032 · 状态 ready

## 技能说明

搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **词类判定完整且口径正确** — 115条词条均须完成10类词类判定，品牌6、竞品10、非购意图15、无效14、低效2、观察3、收割26、头部6、长尾31、微尾2；不得跳类或用总分替代逐词判定
2. **处置与否定粒度选择正确** — 处置分布为否定39、收割26、保留47、观察3；否定词条39条聚合为31个否定单元（短语15、精准16）；竞品词/非购意图→短语，无效/低效→精准
3. **否定核心词与单元聚合正确** — 否定核心词取命中词典词（竞品取竞品词、非购意图取修饰词）或词条本身（无效/低效）；同单元键聚合覆盖词数、点击、订单、GMV与节省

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

- 本地安装：`cp -r xpert-skills/7709037523147214628 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523147214628/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
