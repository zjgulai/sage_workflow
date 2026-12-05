---
name: xpert-7709037445799874358
description: " 触发：跟踪商家任务完成、商家分层经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037445799874358"
  s2: "商家分层经营工作流"
  s3: "跟踪商家任务完成"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 跟踪商家任务完成

> 二级工作流「商家分层经营工作流」· 三级任务「跟踪商家任务完成」· tid `7709037445799874358` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **验收基准与系统底层流水复算准确** — 严格以附件03系统回传完成值为唯一实绩基准并从底层流水（分子/分母/加减项）复算全部36项任务值与目标达成比；正确统计20家商家×36项任务（必选23+加分13）
2. **虚假自报识别与信用扣分准确** — 按TRK-02逐项交叉比对自报与系统回传，精准识别并驳回全部3项虚假自报任务（TK-1116/TK-1129/TK-1130），对应M07(90→85)/M14(86→81)/M15(85→80)各扣信用分5分
3. **95%–99%临界容差边界判定正确** — 按TRK-03严格区分数量推进类与刚性指标类：5项数量类[95%,100%)诚实任务（TK-1105 95.0%/TK-1120 95.0%/TK-1121 96.0%/TK-1128 98.0%/TK-1134 95.0%）判「通过-容差…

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

- 本地安装：`cp -r xpert-skills/7709037445799874358 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037445799874358/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
