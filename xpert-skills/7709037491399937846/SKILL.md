---
name: xpert-7709037491399937846
description: "商品本地化上市工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从源数据到多市场多渠道上架的本地化适配全流程，包括类目映射、属性本地化、规格单位换算、合规申报要素、页面发布与税费配置。本任务聚焦规格单位本地化：将公制源规格按市场计量体系换算为英制/公制本地单位，核验精度与舍入，并对现有本地化导出做全量比对修正。 触发：本地化商品规格单位、商品本地化上市工作流、跨境运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399937846"
  s2: "商品本地化上市工作流"
  s3: "本地化商品规格单位"
  experts: ["AGT-028"]
  source: xpert-answer-pack
---
# 本地化商品规格单位

> 二级工作流「商品本地化上市工作流」· 三级任务「本地化商品规格单位」· tid `7709037491399937846` · 隶属专家 AGT-028 · 状态 ready

## 技能说明

商品本地化上市工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从源数据到多市场多渠道上架的本地化适配全流程，包括类目映射、属性本地化、规格单位换算、合规申报要素、页面发布与税费配置。本任务聚焦规格单位本地化：将公制源规格按市场计量体系换算为英制/公制本地单位，核验精度与舍入，并对现有本地化导出做全量比对修正。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **比对口径与范围建立完整正确** — 以ERP单位字典v3.2（2026-11-20生效）为复核口径，对38个SKU×3市场（Amazon US/Walmart US/Amazon CA）×6规格字段建立684格全量比对；US站英制（FLOZ/OZ/IN/LB）、CA站公制（M…
2. **缺陷识别完整且分类正确** — 684格中53格判定为缺陷，8类齐全：小数截断12、单位漏转8、oz/fl oz混用7、重复换算6、市场单位错配6、手工覆盖丢失6、空值缺失4、文本格式4；按市场AMZ-US 20/WMT-US 18/AMZ-CA 15，按字段容量11、尺…
3. **oz/fl oz混用判定正确** — 7格容量字段在US两站单位码为OZ而非FLOZ（AMZ-US 4、WMT-US 3），数值本身正确——修正仅改单位码不改数值，如BB-BF-120 AMZ-US 4.1 OZ→4.1 FLOZ。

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

- 本地安装：`cp -r xpert-skills/7709037491399937846 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399937846/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
