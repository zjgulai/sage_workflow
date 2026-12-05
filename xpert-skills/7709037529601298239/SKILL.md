---
name: xpert-7709037529601298239
description: " 触发：评估传播增量效果、整合营销传播工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529601298239"
  s2: "整合营销传播工作流"
  s3: "评估传播增量效果"
  experts: ["AGT-029", "AGT-030"]
  source: xpert-answer-pack
---
# 评估传播增量效果

> 二级工作流「整合营销传播工作流」· 三级任务「评估传播增量效果」· tid `7709037529601298239` · 隶属专家 AGT-029, AGT-030 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估窗口与归因口径设定** — 正确锁定基线期2026-05-04至2026-05-31、曝光期2026-06-01至2026-06-21、观察期2026-06-01至2026-06-28，并统一使用曝光期点击+点击后7日窗口；候选批次197批，合规192批、剔除5批。
2. **matched-market反事实与增量GMV实算** — 正确使用12对城市面板，按干预基线GMV×对照GMV增长率逐配对构建反事实；有效配对反事实干预GMV13863273.10元、实际观察GMV15463273.10元、增量GMV1600000.00元、加权提升率11.541286%。
3. **平行趋势、基线污染识别与敏感性** — 正确计算W2-W4平行漂移，有效配对最大漂移0.00652864且全部≤4%；识别P07对照城市深圳平台城市券污染并剔除，全部12对敏感性增量GMV1542052.45元，与主口径差异-57947.55元。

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

- 本地安装：`cp -r xpert-skills/7709037529601298239 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529601298239/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
