---
name: xpert-7709037511326191414
description: "商品本地化上市工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从源数据到多市场多渠道上架的本地化适配全流程，包括类目映射、属性本地化、规格单位换算、合规申报要素、页面发布与税费配置。本任务聚焦跨市场刊登就绪度审查：对Amazon DE/UK与Mercado Libre MX三市场刊登草稿做语言、属性、图片、币种、变体、认… 触发：发布跨境商品页面、商品本地化上市工作流、跨境运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511326191414"
  s2: "商品本地化上市工作流"
  s3: "发布跨境商品页面"
  experts: ["AGT-028"]
  source: xpert-answer-pack
---
# 发布跨境商品页面

> 二级工作流「商品本地化上市工作流」· 三级任务「发布跨境商品页面」· tid `7709037511326191414` · 隶属专家 AGT-028 · 状态 ready

## 技能说明

商品本地化上市工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从源数据到多市场多渠道上架的本地化适配全流程，包括类目映射、属性本地化、规格单位换算、合规申报要素、页面发布与税费配置。本任务聚焦跨市场刊登就绪度审查：对Amazon DE/UK与Mercado Libre MX三市场刊登草稿做语言、属性、图片、币种、变体、认证门控与规格单位的全量合规核验，输出发布建议。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审查范围与口径建立** — 54份草稿（18SKU×3市场）全覆盖、八维度齐全、市场参数作为唯一公式参数源
2. **语言本地化核对** — 逐草稿核对文案语种=市场语种、无中文字符、标题长度≤市场上限
3. **必填属性核对** — 按市场×类目模板核对必填属性全部填写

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

- 本地安装：`cp -r xpert-skills/7709037511326191414 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511326191414/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
