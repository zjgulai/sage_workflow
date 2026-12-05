---
name: xpert-7709037464602955562
description: " 触发：收集供应商准入材料、供应商准入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464602955562"
  s2: "供应商准入工作流"
  s3: "收集供应商准入材料"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 收集供应商准入材料

> 二级工作流「供应商准入工作流」· 三级任务「收集供应商准入材料」· tid `7709037464602955562` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **紧急触发与时间锚点正确** — 明确2025-11-01 09:00断供触发、双11正式期2025-11-08 00:00~2025-11-21 24:00共14天、触发日距大促开始7天；净缺口=96,000+6,000−38,400−24,000=39,600包，占预测…
2. **快速通道适用条件与边界判例正确** — 逐项核验G1~G8：断供触发、品类白名单、主体与生产资质、24个月无重大质量处罚、报告≤12个月且样品通过、最小材料8/8、交付嵌入时间窗、风险分≥70；明确食品/食品接触、跨境外文证照、常规新材料非断供项目不适用本通道
3. **候选供应商硬否决与入选结论正确** — CAND-A嘉兴柔卫卫生用品有限公司入选：报告2025-08-18有效、样品通过、最小材料8/8；CAND-B因样品复测失败淘汰；CAND-C因报告2024-09-28超出12个月淘汰；CAND-D因2024-12-15重大质量行政处罚且M…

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

- 本地安装：`cp -r xpert-skills/7709037464602955562 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464602955562/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
