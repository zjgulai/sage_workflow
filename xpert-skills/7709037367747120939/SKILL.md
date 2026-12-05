---
name: xpert-7709037367747120939
description: " 触发：调整直播商品顺序、直播场控运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037367747120939"
  s2: "直播场控运营工作流"
  s3: "调整直播商品顺序"
  experts: ["AGT-033", "AGT-030"]
  source: xpert-answer-pack
---
# 调整直播商品顺序

> 二级工作流「直播场控运营工作流」· 三级任务「调整直播商品顺序」· tid `7709037367747120939` · 隶属专家 AGT-033, AGT-030 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **指标口径与复算完整** — 正确写出并应用CTR、商品转化率、商品卡GPM、退款率公式；明确调整前5个窗口与调整后4个窗口；主要指标能由附件02明细复算
2. **流量预警与在线联动判断正确** — 识别黄色预警；说明连续两个窗口在线达成率低于90%、峰值跌幅23.5%；明确无连续5分钟零进场，不判流量中断或红色预警
3. **主动前置SKU识别准确** — 准确识别FW-80、BF-150、TK-100为主动前置对象，并给出CTR基准比、GPM基准比、转化率、库存、退款率证据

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

- 本地安装：`cp -r xpert-skills/7709037367747120939 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037367747120939/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
