---
name: xpert-7709037511327551286
description: " 触发：评估推荐模型偏差、推荐搜索算法运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511327551286"
  s2: "推荐搜索算法运营工作流"
  s3: "评估推荐模型偏差"
  experts: ["AGT-024", "AGT-049"]
  source: xpert-answer-pack
---
# 评估推荐模型偏差

> 二级工作流「推荐搜索算法运营工作流」· 三级任务「评估推荐模型偏差」· tid `7709037511327551286` · 隶属专家 AGT-024, AGT-049 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估窗口与事件剔除口径正确** — 基线窗=2025-11-01~11-07（7天）、评估窗=2025-11-28~12-12剔除事件日12-01~03后聚合口径=12天、11-08~11-27双11段仅趋势参考，三口径全部正确且前后一致
2. **FB-01 Top商家集中度判定正确** — Top10%商家曝光份额46.3%→55.9%（+9.6pp）判L2显著马太（≥8pp）；可附Top5%30.3%→39.6%/Top20%65.9%→73.8%佐证
3. **FB-02 Gini系数计算与判定正确** — Gini 0.607→0.687（+0.080）判L2（升幅≥0.05）；HHI 159→272（+113）可作辅助证据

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

- 本地安装：`cp -r xpert-skills/7709037511327551286 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511327551286/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
