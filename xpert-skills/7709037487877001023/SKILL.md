---
name: xpert-7709037487877001023
description: "商品上架发布工作流是「供应链/渠道运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新品上架批次管理、渠道属性配置、类目映射、合规校验与上架发布的全链路，编排原子Skill并交付可追溯的上架配置资产。 触发：配置商品渠道属性、商品上架发布工作流、渠道运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487877001023"
  s2: "商品上架发布工作流"
  s3: "配置商品渠道属性"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 配置商品渠道属性

> 二级工作流「商品上架发布工作流」· 三级任务「配置商品渠道属性」· tid `7709037487877001023` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

商品上架发布工作流是「供应链/渠道运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新品上架批次管理、渠道属性配置、类目映射、合规校验与上架发布的全链路，编排原子Skill并交付可追溯的上架配置资产。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多渠道属性配置完整且正确** — 40个配置对全部完成属性配置核对：按渠道必填属性清单∩商品类目适用属性形成有效必填集，共563行属性核对明细，已配置557行、缺失6行；缺失项为P-04配料（天猫/京东/跨境）、P-06用法用量（天猫/跨境）、P-07英文描述（跨境）
2. **类目映射判定正确** — 40个配置对映射判定全部正确：36对已映射、4对未映射；未映射为P-01跨境（婴儿服饰）、P-02跨境与P-08跨境（婴儿用品）、P-04抖音（婴儿食品）；映射表30行（5渠道×6类目）状态与路径完整
3. **合规规则校验正确** — 166行规则核对全部正确：通过131行、不通过31行、提示4行；不通过覆盖禁用词命中（P-05/P-06标题含绝对化用语）、认证缺失（P-04 SC编号、跨境FDA/CE或MSDS）、主图数量不足、商品视频要求不满足等；提示4行均为P-08…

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

- 本地安装：`cp -r xpert-skills/7709037487877001023 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487877001023/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
