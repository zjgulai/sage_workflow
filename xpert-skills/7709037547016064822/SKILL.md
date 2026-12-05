---
name: xpert-7709037547016064822
description: "品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场分析、角色定位、经营目标设定到资源配置的年度规划闭环。 触发：定义品类角色定位、品类战略规划工作流、品类战略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037547016064822"
  s2: "品类战略规划工作流"
  s3: "定义品类角色定位"
  experts: ["AGT-008", "AGT-007"]
  source: xpert-answer-pack
---
# 定义品类角色定位

> 二级工作流「品类战略规划工作流」· 三级任务「定义品类角色定位」· tid `7709037547016064822` · 隶属专家 AGT-008, AGT-007 · 状态 ready

## 技能说明

品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场分析、角色定位、经营目标设定到资源配置的年度规划闭环。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **CR-01~08决策树与8类目角色判定完整正确** — 严格按CR-02首个命中顺序（CR-03→CR-08）完成8大类目角色判定并给出唯一命中规则编号（CR-03/04/05/06/07/08），角色分布统计分母标注为8类目净销售额总计¥120,141,500.00
2. **清仓退出品判定与边界辨析准确** — 精准判定CAT-08为清仓退出品（CR-03：净销同比-14.54%<-5%、库龄27.4%>=20%、净利率-5.58%<0%）；同时明确辨析CAT-06玩具虽同比-4.08%且库龄17.9%，但均未越过-5.0%/20.0%清仓阈值且净…
3. **培育品外部口径与明星品边界区分正确** — 联算附件01净销售额与附件02 TAM判定CAT-07健康器械为培育品（CR-04：行业+26.5%>=18%、市占率1.43%<=3.0%、毛利52.97%>=42%）；同时判定CAT-04洗护虽行业+19.5%>=18%但市占率5.20…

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

- 本地安装：`cp -r xpert-skills/7709037547016064822 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037547016064822/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
