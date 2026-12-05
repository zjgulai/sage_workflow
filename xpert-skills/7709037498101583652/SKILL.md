---
name: xpert-7709037498101583652
description: "指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。 触发：配置经营数据看板、指标体系与经营看板工作流、BI配置工程师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498101583652"
  s2: "指标体系与经营看板工作流"
  s3: "配置经营数据看板"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 配置经营数据看板

> 二级工作流「指标体系与经营看板工作流」· 三级任务「配置经营数据看板」· tid `7709037498101583652` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **指标卡片配置缺陷识别与分类完整准确** — 24张草案逐张核查出合规通过14张、需修正配置7张（CARD-02/04/05/06/10/13/16）、高危阻断3张（CARD-08/19/23），并注明补建2张缺口卡后有效上线25张
2. **多币种汇率口径与6站点经营基线重算正确** — 严格使用USD=7.10、EUR=7.80、MXN=0.41折算6站点近7日数据：总毛GMV ¥5,300,860.00（$746,600.00）、总净GMV ¥4,959,658.85（$698,543.50）、北美57.25%/欧洲29…
3. **公式、图表、时效、时区与归因窗口规范整改正确** — 精准指出并修正CARD-02原币直加(CFG-02)、CARD-04 EUR=7.50(CFG-02)、CARD-05饼图误用(CFG-03)、CARD-06混合时区未对齐(CFG-04)、CARD-10 ACoS分母误用Gross_GMV…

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

- 本地安装：`cp -r xpert-skills/7709037498101583652 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498101583652/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
