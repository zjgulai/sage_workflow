---
name: xpert-7709037347878866751
description: "品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场分析、角色定位、经营目标设定到资源配置的年度规划闭环。 触发：定义品类角色定位、品类战略规划工作流、品类战略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037347878866751"
  s2: "品类战略规划工作流"
  s3: "定义品类角色定位"
  experts: ["AGT-008", "AGT-007"]
  source: xpert-answer-pack
---
# 定义品类角色定位

> 二级工作流「品类战略规划工作流」· 三级任务「定义品类角色定位」· tid `7709037347878866751` · 隶属专家 AGT-008, AGT-007 · 状态 ready

## 技能说明

品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场分析、角色定位、经营目标设定到资源配置的年度规划闭环。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多币种EUR折USD与合作店明细对账正确** — 严格按CR-01对Amazon EU（DE/UK）EUR流水以ROUND(EUR×7.80/7.10, 2)折算USD，全品牌8品类LTM含税GMV=$22,528,647.90（CNY对照 ¥159,953,400.09）、不含税净营收$…
2. **规则树CR-02~CR-08完整执行且角色全部正确** — 按CR-03→CR-04→CR-05→CR-06→CR-07→CR-08首个命中原则逐一判定8品类：清仓1（CAT-08）、培育1（CAT-05）、流量1（CAT-03）、明星1（CAT-02）、利润2（CAT-01/CAT-04）、防御2…
3. **清仓品判定与CAT-07边界辨析正确** — 识别CAT-08为清仓品（同比-11.8%<-6.0%且库龄24.7%>=15.0%，CR-03）；明确辨析CAT-07虽库龄19.6%>=15.0%但同比-3.5%>-6.0%未触清仓线，应判防御品（CR-08）+双预警处置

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

- 本地安装：`cp -r xpert-skills/7709037347878866751 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037347878866751/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
