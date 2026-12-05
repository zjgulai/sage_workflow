---
name: xpert-7709037467470958372
description: " 触发：设计直播互动机制、直播策划与排品工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467470958372"
  s2: "直播策划与排品工作流"
  s3: "设计直播互动机制"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 设计直播互动机制

> 二级工作流「直播策划与排品工作流」· 三级任务「设计直播互动机制」· tid `7709037467470958372` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **日常自播边界与规则口径准确** — 严格遵循INT-D-01~08：2025-11-27抖音日常品牌自播4小时（18:00~22:00）12节点总预算硬上限¥18,000.00（纯CNY）；单节点白嫖率红线≤30%、单节点CPF≤¥15.00/粉、全盘场均CPF目标≤¥9.0…
2. **节点变动总成本与物料/券口径复算准确** — 按INT-D-02逐节点精确计算：节点总成本=发放份数×单份净采购成本+发券张数×预计核销率×单张面额；其中0.01元体验装MAT-06净采购成本为4.51+1.50-0.01=6.00元/份；初选总成本=¥21,500.00（实物¥11,…
3. **初选方案审计与5大违规节点识别完整** — 准确识别初选方案超预算+¥3,500.00（119.44%），并精准定位5个违规节点及命中规则：N01(PLAY-01现金红包：白嫖60%/CPF ¥200)、N03(PLAY-02大额福袋：白嫖50%/CPF ¥26)、N05(PLAY-…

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

- 本地安装：`cp -r xpert-skills/7709037467470958372 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467470958372/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
