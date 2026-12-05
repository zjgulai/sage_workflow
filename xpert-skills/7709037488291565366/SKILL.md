---
name: xpert-7709037488291565366
description: " 触发：调整直播商品顺序、直播场控运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488291565366"
  s2: "直播场控运营工作流"
  s3: "调整直播商品顺序"
  experts: ["AGT-033", "AGT-030"]
  source: xpert-answer-pack
---
# 调整直播商品顺序

> 二级工作流「直播场控运营工作流」· 三级任务「调整直播商品顺序」· tid `7709037488291565366` · 隶属专家 AGT-033, AGT-030 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **应急触发条件判定完整且量化正确** — 同时判定三类触发源：NB-DB03净可售128-62-30=36<80为缺货硬触发；TOY-BL01平台状态违规下架为合规硬触发；在线人数18,600→12,840降幅31.0%≥25%，且连续两个5分钟窗口CTR 5.5%/5.1%、GP…
2. **调整范围与冻结线正确** — position1~7已执行、position8（HT-01，21:10-21:20）正在执行均冻结；仅调整position9~18（21:20-23:00）；CS-200第14位与FM-01第15位作为固定承诺纳入硬约束
3. **商品转化口径与优先级分计算正确** — 按CTR=点击/曝光、转化率=订单/点击、GPM=GMV/曝光×1000、退款率=退款订单/订单复算；流量承接分按CTR目标8%与类目GPM基准加权，优先级=30%流量承接+25%转化+20%库存+15%券+10%稳定；关键分NB-DB04…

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

- 本地安装：`cp -r xpert-skills/7709037488291565366 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488291565366/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
