---
name: xpert-7709037538740653865
description: "推荐搜索算法运营工作流是「增长/算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐场景定义、特征工程、召回排序策略、搜索运营与效果评估的全周期管理。 触发：构建推荐特征集合、推荐搜索算法运营工作流、推荐算法运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538740653865"
  s2: "推荐搜索算法运营工作流"
  s3: "构建推荐特征集合"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 构建推荐特征集合

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「构建推荐特征集合」· tid `7709037538740653865` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「增长/算法运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐场景定义、特征工程、召回排序策略、搜索运营与效果评估的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **样本与标签口径正确** — 按REV-01：训练窗口2025-11-01~11-30（双11+黑五）样本50,000，标签=曝光后7日内点击=1，正例3,000/负例47,000、CTR=6.0%；OOT窗口2025-12-16~2026-01-15样本60,000仅…
2. **分箱统计复算正确** — 对45个特征逐箱复算附件02：每特征样本数合计=50,000（含缺失箱）、点击数合计=3,000；缺失箱单列参与IV/PSI——F-U35缺6,200(12.4%)/F-U36缺9,100(18.2%)/F-U37缺5,800(11.6%)…
3. **IV计算与分档正确** — 按REV-03：pos%=点击/3,000、neg%=未点击/47,000、WoE=ln(pos%/neg%)、IV=Σ(pos%-neg%)×WoE；分档≥0.30强/0.10~0.30中/0.02~0.10弱/<0.02极弱；抽查：F-…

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

- 本地安装：`cp -r xpert-skills/7709037538740653865 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538740653865/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
