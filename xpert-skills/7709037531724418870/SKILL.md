---
name: xpert-7709037531724418870
description: "商品与内容治理工作流是「平台治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖违规线索受理、规则匹配、证据核验、处置审批与整改跟踪的全链路质量门禁。 触发：匹配平台处置规则、商品与内容治理工作流、内容治理运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531724418870"
  s2: "商品与内容治理工作流"
  s3: "匹配平台处置规则"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 匹配平台处置规则

> 二级工作流「商品与内容治理工作流」· 三级任务「匹配平台处置规则」· tid `7709037531724418870` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

商品与内容治理工作流是「平台治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖违规线索受理、规则匹配、证据核验、处置审批与整改跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **同案异判映射矩阵完整正确** — 12案×4端共48个判定格全部给出判定结论：违规命中36/边界待复核5/证据不足2/未命中2/不适用3；矩阵逐格标注规则编号
2. **规则条款匹配正确** — 每个违规命中格匹配本端正确规则编号：CS-01天猫TM-01/京东JD-01/抖音DY-01/小程序WX-01；CS-07抖音归DY-06诱导互动而非DY-01；CS-08小程序按WX-04联动条款归WX-01
3. **违规定义边界差异识别** — 识别并正确处理边界差异：检测报告时效天猫≤6个月vs京东≤12个月vs小程序备案制无时效（CS-03）；导流豁免范围各异（CS-04/05）；功效宣称归口不同（CS-02京东待证明表述、小程序WX-06）；资质宣称归属不同（CS-10小程序…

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

- 本地安装：`cp -r xpert-skills/7709037531724418870 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531724418870/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
