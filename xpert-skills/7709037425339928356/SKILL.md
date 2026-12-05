---
name: xpert-7709037425339928356
description: " 触发：收集供应商准入材料、供应商准入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425339928356"
  s2: "供应商准入工作流"
  s3: "收集供应商准入材料"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 收集供应商准入材料

> 二级工作流「供应商准入工作流」· 三级任务「收集供应商准入材料」· tid `7709037425339928356` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **收集范围与总量口径正确** — 明确8家供应商×12类材料=96项材料实例；每家73个必填字段，字段校验总量8×73=584个；范围覆盖营业执照、法人身份证明、生产许可、体系认证、检测报告、环安声明、银行账户、税务开票、厂房证明、产能设备、合规承诺、授权委托
2. **提交进度与材料项完整性统计正确** — 统计截至2025-12-22已提交91/96项（94.8%）、未提交5项（5.2%）；完整通过66项（68.8%）；开放缺口30项，其中致命6项、一般11项、提示13项
3. **字段级完整性校验正确** — 逐字段计算已收523/584个、字段完整率89.6%；缺失61个字段，其中致命12个、一般25个、提示24个；未提交材料按该类全部必填字段缺失处理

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

- 本地安装：`cp -r xpert-skills/7709037425339928356 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425339928356/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
