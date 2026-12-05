---
name: xpert-7709037446717411108
description: " 触发：验证门店系统链路、门店开业筹备工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717411108"
  s2: "门店开业筹备工作流"
  s3: "验证门店系统链路"
  experts: ["AGT-025", "AGT-024"]
  source: xpert-answer-pack
---
# 验证门店系统链路

> 二级工作流「门店开业筹备工作流」· 三级任务「验证门店系统链路」· tid `7709037446717411108` · 隶属专家 AGT-025, AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次总账与链路基准完整** — 完整覆盖48条联调用例的批次总账与门店×链路矩阵，正确引用四链路P95阈值与恢复SLA基准
2. **五维判定规则执行正确** — 按附件04规则对48条用例逐维判定五维等级，各维分布与恰压线档位归属正确
3. **综合分级与阻断判例识别** — 综合等级取五维最高严重度，分布一致20/轻微13/重大10/阻断5，阻断判例五例维度归因正确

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

- 本地安装：`cp -r xpert-skills/7709037446717411108 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717411108/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
