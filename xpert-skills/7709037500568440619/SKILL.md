---
name: xpert-7709037500568440619
description: " 触发：监控广告消耗进度、效果广告投放工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500568440619"
  s2: "效果广告投放工作流"
  s3: "监控广告消耗进度"
  experts: ["AGT-032"]
  source: xpert-answer-pack
---
# 监控广告消耗进度

> 二级工作流「效果广告投放工作流」· 三级任务「监控广告消耗进度」· tid `7709037500568440619` · 隶属专家 AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **档期权重与计划消耗基线复算正确** — 准确锁定档期2026-02-20~2026-03-08共17天、业务日第9天、剩余8天；档期权重18.40、已发生权重9.45、计划进度51.36%；累计计划消耗636,847.89元、累计实际消耗635,799.30元、偏差-1,048.…
2. **消耗进度轨道判定完整准确** — 逐计划计算进度比并正确分组：超速红警3个（DY-VIDEO 1.1706、PDD-NEW 1.1466、PDD-PRICE 1.1060）、欠速橙警5个（TM-INTEREST 0.8929、JD-RETARGET 0.8803、DY-LI…
3. **滚动7日ROI与当日补充判定正确** — 滚动7日口径必须为2026-02-22~2026-02-28含业务日；总滚动消耗501,019.95元、GMV1,865,927.14元、ROI3.7243；ROI红警4个（DY-VIDEO 0.6449、PDD-NEW 0.6317、XH…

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

- 本地安装：`cp -r xpert-skills/7709037500568440619 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500568440619/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
