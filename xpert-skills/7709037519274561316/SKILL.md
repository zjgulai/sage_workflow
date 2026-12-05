---
name: xpert-7709037519274561316
description: " 触发：定义品牌目标受众、品牌定位与传播规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274561316"
  s2: "品牌定位与传播规划工作流"
  s3: "定义品牌目标受众"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 定义品牌目标受众

> 二级工作流「品牌定位与传播规划工作流」· 三级任务「定义品牌目标受众」· tid `7709037519274561316` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **互斥受众细分框架完整性** — 正确按客户来源（纸尿裤老客/品类新客）×区域层级（一二线/下沉市场）×主场景建立8个互斥细分，逐户映射120户样本，无遗漏、无重复、无串项，并清楚说明每个细分的定义边界。
2. **合格目标判定与边界口径** — 严格按高意向、装备缺口、可触达三项同时成立判定合格目标；识别合格目标样本75户，样本目标合格率62.500000%，购买意愿恰好70分计入高意向。
3. **纸尿裤老客180天迁移分析** — 正确计算96名纸尿裤老客中180天内迁移31人，整体迁移率32.291700%；一二线19/48，下沉12/48；恰好180天计入、181天不计入。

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

- 本地安装：`cp -r xpert-skills/7709037519274561316 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274561316/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
