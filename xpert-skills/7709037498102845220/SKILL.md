---
name: xpert-7709037498102845220
description: "推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。 触发：监控推荐模型漂移、推荐搜索算法运营工作流、算法运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498102845220"
  s2: "推荐搜索算法运营工作流"
  s3: "监控推荐模型漂移"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 监控推荐模型漂移

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「监控推荐模型漂移」· tid `7709037498102845220` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

推荐搜索算法运营工作流是「智能算法与数据应用」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖推荐与搜索流量的分布监控、模型效果评估、策略参数配置与训练迭代等原子Skill，交付「可度量、可归因、可干预的流量与模型运营结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控口径与窗口正确** — 对比基线=2026-01-06~09（年货节前4天）、漂移期=2026-01-10~13、2025-12-26~2026-01-05仅趋势参考；识别监控期内无模型版本变更；连续N日按自然日；已登记事件单元格按DR-07剔除
2. **PSI计算与DR-01分级正确** — 5项特征PSI全部正确：用户活跃度分层0.1762→L2显著漂移、新客获客渠道分布0.1100→L1、曝光商品价格带0.0684→L1、曝光商品类目分布0.0125→稳定、流量位曝光占比0.0010→稳定
3. **人群结构变化量化正确** — 全站新客曝光占比8.41%→24.41%（+16.0pp、增幅+190%）触发DR-02 L1（≥10pp）；分流量位FEED 11.8%→37.2%为主落位；DR-09专项触发（占比≥20%且增幅≥100%）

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

- 本地安装：`cp -r xpert-skills/7709037498102845220 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498102845220/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
