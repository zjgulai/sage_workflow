---
name: xpert-7709037514233106217
description: " 触发：提交商家清退审批、商家清退工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233106217"
  s2: "商家清退工作流"
  s3: "提交商家清退审批"
  experts: ["AGT-024", "AGT-027"]
  source: xpert-answer-pack
---
# 提交商家清退审批

> 二级工作流「商家清退工作流」· 三级任务「提交商家清退审批」· tid `7709037514233106217` · 隶属专家 AGT-024, AGT-027 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次对象与计数闭合** — 正确识别协商退出批次共36户；直提受理20户、补正后受理8户、拦截转普通协商5户、误提简化驳回3户，四类合计36户
2. **七项简化通道适用条件复核** — 按SC-01~SC-07逐户判定，适用28户、不适用8户；七类不适用维度分别覆盖意愿、强制触发、订单、售后、投诉、清算、保证金
3. **主动退出意愿确认双录核验** — 正确执行录音≥180秒、录像≥120秒、录制≤10天、身份核验通过、三项关键声明齐全、音视频差≤15分钟；最终双录有效35户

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

- 本地安装：`cp -r xpert-skills/7709037514233106217 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233106217/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
