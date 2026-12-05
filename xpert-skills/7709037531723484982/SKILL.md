---
name: xpert-7709037531723484982
description: "推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。 触发：监控推荐模型漂移、推荐搜索算法运营工作流、算法运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723484982"
  s2: "推荐搜索算法运营工作流"
  s3: "监控推荐模型漂移"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 监控推荐模型漂移

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「监控推荐模型漂移」· tid `7709037531723484982` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SRM分桶校验判定正确** — 逐日核对B桶实际占比vs计划：6日偏差≤0.5pp通过；12-09实际12.1%vs计划30%（-17.9pp）判SRM异常并按GA-07剔除（对照A桶同日一并剔除），有效灰度日=6天
2. **AA校验（GA-02）结论正确** — 计算A桶 vs基线5项特征PSI全部<0.05（≈0.0000~0.0001），得出分流均匀、环境稳定、B桶对比有效，漂移可归因模型变更而非环境的结论
3. **B桶PSI计算与GA-03分级正确** — 5项特征B桶PSI全部正确：活跃度0.0001、类目分布0.0968、价格带0.1515、商家层级0.0460、流量位0.0003；分级=价格带≥0.15判L2显著漂移，类目分布0.05~0.15判L1，其余3项<0.05判稳定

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

- 本地安装：`cp -r xpert-skills/7709037531723484982 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723484982/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
