---
name: xpert-7709037531724271414
description: " 触发：配置客户触达策略、客户生命周期运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531724271414"
  s2: "客户生命周期运营工作流"
  s3: "配置客户触达策略"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 配置客户触达策略

> 二级工作流「客户生命周期运营工作流」· 三级任务「配置客户触达策略」· tid `7709037531724271414` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **阶段池与矩阵维度正确** — 客户池52,000人划分为6个互斥阶段：L1新客认知8,600、L2兴趣互动6,400、L3首购转化10,200、L4复购培育14,800、L5忠诚会员7,600、L6沉睡流失4,400；矩阵=6阶段×6渠道=36格
2. **渠道准入判定正确** — 覆盖率≥30%准入：14格N/A（L1/L2企微+社群+站内信、L3/L4企微+社群、L6 Push+企微+社群+站内信），22格进入评分；L6 SMS覆盖率30%贴边准入
3. **优先级评分与分级正确** — 格优先级分=阶段价值分×渠道适配分÷100；分级P0≥60/P1 40~59.99/P2 20~39.99/P3<20；结果P0=7、P1=11、P2=4、P3=0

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

- 本地安装：`cp -r xpert-skills/7709037531724271414 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531724271414/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
