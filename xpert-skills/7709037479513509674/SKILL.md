---
name: xpert-7709037479513509674
description: "商品本地化上市工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从源数据到多市场多渠道上架的本地化适配全流程，包括类目映射、属性本地化、规格单位换算、跨境税费配置、页面内容发布与上线就绪校验。 触发：配置跨境商品税费、商品本地化上市工作流、跨境运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479513509674"
  s2: "商品本地化上市工作流"
  s3: "配置跨境商品税费"
  experts: ["AGT-028"]
  source: xpert-answer-pack
---
# 配置跨境商品税费

> 二级工作流「商品本地化上市工作流」· 三级任务「配置跨境商品税费」· tid `7709037479513509674` · 隶属专家 AGT-028 · 状态 ready

## 技能说明

商品本地化上市工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从源数据到多市场多渠道上架的本地化适配全流程，包括类目映射、属性本地化、规格单位换算、跨境税费配置、页面内容发布与上线就绪校验。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核算口径与参数源建立** — 以附件01任务书为唯一口径源；目的国税制底稿与渠道规则底稿作为全部公式唯一参数源；计税基价、免税判定基价、VAT模式与精度规则正确
2. **商品税费底稿修正** — 30个SKU全覆盖：3条HS映射错误按类目规则修正、3条含税申报价按所含税率还原未税、促销价合规与成本覆盖校验执行
3. **目的国关税与VAT/IVA核算** — 120个SKU×国家行全部公式复算：CIF、免税判定、有效税率（HS命中/品类默认兜底）、关税额、VAT/IVA三模式判定与税额、含税完税价、本地币折算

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

- 本地安装：`cp -r xpert-skills/7709037479513509674 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479513509674/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
