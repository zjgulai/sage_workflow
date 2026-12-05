---
name: xpert-7709037506008878884
description: " 触发：编写直播执行脚本、直播策划与排品工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506008878884"
  s2: "直播策划与排品工作流"
  s3: "编写直播执行脚本"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 编写直播执行脚本

> 二级工作流「直播策划与排品工作流」· 三级任务「编写直播执行脚本」· tid `7709037506008878884` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **120.0min闭环时间轴校验正确** — 14个主时段严格覆盖00:00~120:00（开场5.0min+10核心SKU 100.0min+半点脉冲5.0min+整点脉冲5.0min+尾声5.0min），零重叠无断档闭合
2. **SKU四小节拆解公式执行准确** — 10个核心SKU均按「30s痛点钩子→实物对比演示→价盘赠品拆解→逼单倒计时上车」拆分，首节固定0.5min；40个SKU小节+4非SKU节=44行
3. **10核心SKU排品交替与商业目标准确** — 涵盖全部10款核心SKU且相邻SKU一级/二级类目零连续重复；总目标单量4,715单、目标GMV ¥610,415.00（上半场60.71%/下半场39.29%）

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

- 本地安装：`cp -r xpert-skills/7709037506008878884 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506008878884/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
