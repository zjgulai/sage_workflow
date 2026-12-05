---
name: xpert-7709037479513034538
description: "指标体系与经营看板工作流是「数据治理与经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖指标口径定义、血缘梳理、看板配置、版本发布的全链路，编排原子Skill并交付可追溯的指标资产。 触发：定义经营指标口径、指标体系与经营看板工作流、经营分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479513034538"
  s2: "指标体系与经营看板工作流"
  s3: "定义经营指标口径"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 定义经营指标口径

> 二级工作流「指标体系与经营看板工作流」· 三级任务「定义经营指标口径」· tid `7709037479513034538` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

指标体系与经营看板工作流是「数据治理与经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖指标口径定义、血缘梳理、看板配置、版本发布的全链路，编排原子Skill并交付可追溯的指标资产。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **候选指标受理与筛选判定（REQ-01~15）** — 15项候选申报全部给出明确受理结论：12项正式立项（MK-01~12），REQ-13驳回（违反GOV-01/08无客观公式与业务绑定）、REQ-14合并归档至MK-03+MK-12（违反GOV-04混窗/浏览归因）、REQ-15退回补数仓（…
2. **V1.0口径定义完整性与分母显式（GOV-01）** — MK-01~12全部给出唯一公式、显式分子分母、清洗边界、GOV引用与V1.0/2025-11-01生效日；比率指标（ROAS/ACoS/TACoS/CTR/新客占比/14d敏度）及单价（CPC/CAC）均明示分母
3. **多币种FX基准折算与USD/CNY对照（GOV-03）** — 统一USD主口径并按USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41逐笔ROUND(原币×对CNY汇率÷7.10,2)折算；TikTok Shop UK按USD直接计价；汇总输出CNY对照（×7.10）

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

- 本地安装：`cp -r xpert-skills/7709037479513034538 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479513034538/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
