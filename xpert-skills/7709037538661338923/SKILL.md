---
name: xpert-7709037538661338923
description: "店铺页面运营工作流是「独立站/店铺装修与大促组件」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销活动方案承接、组件类型与投放位配置、折扣与人群策略落地、预算与合规校验的完整链路。 触发：配置店铺营销组件、店铺页面运营工作流、独立站运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538661338923"
  s2: "店铺页面运营工作流"
  s3: "配置店铺营销组件"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 配置店铺营销组件

> 二级工作流「店铺页面运营工作流」· 三级任务「配置店铺营销组件」· tid `7709037538661338923` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

店铺页面运营工作流是「独立站/店铺装修与大促组件」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销活动方案承接、组件类型与投放位配置、折扣与人群策略落地、预算与合规校验的完整链路。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **组件配置覆盖完整** — 输出3类组件实例：CP-01品类券承接区（F2楼层）、RK-01热销榜单（F3楼层）、ST-01库存紧张标记（F4瀑布流SKU卡），均含生效窗口2026-03-01~03-08、目标人群、展示规则、适用SKU数、预算、CTR假设与规则引用
2. **榜单资格与TOP8排序正确** — 榜单候选=白名单∩库存覆盖≥15天∩近30天销量≥200件，共10个；按近30天GMV=近30天销量×售价降序取TOP8：M01(172,220)/S01(130,680)/S02(117,720)/M02(116,620)/XL01(92…
3. **券适用三重判定正确** — 券适用=白名单∩覆盖≥10天∩券后毛利率≥28%（按满150减20折算(售价-20-成本)/(售价-20)），共12个：S02/M01/M02/XL01/XL02/XXL01/XXL02/G01/G02/G03/T01/T02；剔除NB01…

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

- 本地安装：`cp -r xpert-skills/7709037538661338923 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538661338923/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
