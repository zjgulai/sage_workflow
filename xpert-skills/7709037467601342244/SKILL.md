---
name: xpert-7709037467601342244
description: "转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。 触发：制定转化实验假设、转化率优化工作流、CRO实验经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467601342244"
  s2: "转化率优化工作流"
  s3: "制定转化实验假设"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 制定转化实验假设

> 二级工作流「转化率优化工作流」· 三级任务「制定转化实验假设」· tid `7709037467601342244` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行HY-01~10规则体系** — 对5个候选完成单变量核验、ICE评分、样本量与分流测算、排序选定；对4个边界提议逐条判定；交付覆盖比选/效应量/样本量/假设书/边界/排期/口径七块
2. **基线复核准确** — 正确计算曝光66,800/支付30,594/放弃36,206、完成率45.80%、放弃率54.20%；正价运费cohort放弃率60.21% vs 免邮42.70%（差距17.51pp）、正价cohort放弃事件占比72.97%
3. **候选假设独立性与单变量判定** — 5个候选各自给出独立假设陈述（若X则Y因为Z）且每个自变量只改一个运费展示模板变量；BX-01三变量捆绑被识别并驳回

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

- 本地安装：`cp -r xpert-skills/7709037467601342244 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467601342244/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
