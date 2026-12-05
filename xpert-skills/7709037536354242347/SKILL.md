---
name: xpert-7709037536354242347
description: "指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。 触发：发布指标口径版本、指标体系与经营看板工作流、指标治理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536354242347"
  s2: "指标体系与经营看板工作流"
  s3: "发布指标口径版本"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 发布指标口径版本

> 二级工作流「指标体系与经营看板工作流」· 三级任务「发布指标口径版本」· tid `7709037536354242347` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

指标体系与经营看板工作流是「经营管理与数据分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营指标从定义、口径登记、血缘梳理、看板配置到版本发布的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **六项升级映射与字典处置完整准确** — UPG-01~06全部映射到具体指标及变更类型：UPG-01重分类FBA长仓与移除费入COGS并新增M-CB-LTSF-02；UPG-02扣除DE 19% IOSS VAT与MX 16% IVA及关税入COGS（重整M-CB-TAX-01）…
2. **多币种折算基准与Q3净收入复算准确** — 正确使用USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41折算基准复算Q3净收入：旧口径$2,376,084.00（¥16,870,196.40）→新口径$2,207,924.83（¥15,676,266.29），…
3. **毛利率与贡献利润率历史波动测算完整** — Q3毛利率由56.82%（$1,350,184.00/$2,376,084.00）降至51.68%（$1,141,006.52/$2,207,924.83），变化-5.14pp；贡献利润率由20.83%（$494,940.50/$2,376…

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

- 本地安装：`cp -r xpert-skills/7709037536354242347 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536354242347/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
