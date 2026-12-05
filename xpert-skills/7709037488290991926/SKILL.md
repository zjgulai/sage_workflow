---
name: xpert-7709037488290991926
description: "内容选题与排期工作流是“内容营销与社媒运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求池就绪”启动，编排原子Skill完成选题评估、排期规划、冲突消解与发布执行，交付可复核的内容发布排期；其中受众偏好分析为选题前置输入。 触发：分析目标受众内容偏好、内容选题与排期工作流、内容策略分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488290991926"
  s2: "内容选题与排期工作流"
  s3: "分析目标受众内容偏好"
  experts: ["AGT-030"]
  source: xpert-answer-pack
---
# 分析目标受众内容偏好

> 二级工作流「内容选题与排期工作流」· 三级任务「分析目标受众内容偏好」· tid `7709037488290991926` · 隶属专家 AGT-030 · 状态 ready

## 技能说明

内容选题与排期工作流是“内容营销与社媒运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求池就绪”启动，编排原子Skill完成选题评估、排期规划、冲突消解与发布执行，交付可复核的内容发布排期；其中受众偏好分析为选题前置输入。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **数据清洗与有效样本量正确** — 按CD-001~006剔除测试4+投流30+低质22+低曝光57（曝光<5000）=113条，剩691条有效样本；分母声明正确（四率分母均=曝光）
2. **偏好指数口径与权重正确** — PI=Σw_i×(r_gi/r_i)，i∈{完播率,收藏率,评论率,分享率}；权重w=(完播0.40/收藏0.30/评论0.20/分享0.10)；r_i为全有效样本加权基准率（完播0.385/收藏0.052/评论0.020/分享0.018）
3. **品类偏好总榜准确** — 五品类PI与判定正确：直播切片1.354偏好高>测评1.076>育儿攻略1.018>生活方式0.951>科普0.786偏好低；排序正确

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

- 本地安装：`cp -r xpert-skills/7709037488290991926 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488290991926/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
