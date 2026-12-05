---
name: xpert-7709037456608153407
description: "商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。 触发：关联商品类目体系、商品主数据维护工作流、类目运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456608153407"
  s2: "商品主数据维护工作流"
  s3: "关联商品类目体系"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 关联商品类目体系

> 二级工作流「商品主数据维护工作流」· 三级任务「关联商品类目体系」· tid `7709037456608153407` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **范围与类目树基线正确** — 明确后台46个三级叶子中42个启用且纳入首批、4个停用或不入首批；平台45个三级叶子；首批1911个在售SKU、月均GMV 6327.8万元；目标必须是存在、启用、支持入驻的三级叶子
2. **三层结构差异与跨域映射解释正确** — 说明后台辅食喂养拆到平台奶粉辅食+喂养用品两个L1，后台洗护清洁拆到尿裤湿巾+洗护清洁两个L1；三层核验结果为35个三层语义一致、2个多对一聚合、3个兜底挂载、1个条件拆分、1个人工复核
3. **草稿逐行核验与错误隔离完整** — 46行草稿中31行通过、15行隔离，隔离率15/46=32.6%；通过行覆盖31个首批叶子，覆盖率31/42=73.8%；错误码分布E001×1、E002×4、E003×1、E004×2、E005×1、E007×1、E008×2、E009×…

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

- 本地安装：`cp -r xpert-skills/7709037456608153407 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456608153407/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
