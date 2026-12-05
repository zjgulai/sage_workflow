---
name: xpert-7709037464602005290
description: "转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。 触发：制定转化实验假设、转化率优化工作流、CRO实验经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464602005290"
  s2: "转化率优化工作流"
  s3: "制定转化实验假设"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 制定转化实验假设

> 二级工作流「转化率优化工作流」· 三级任务「制定转化实验假设」· tid `7709037464602005290` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **单变量假设结构化完整** — 按「因为/如果/那么/衡量」完整陈述EXP-PDP-VIDEO-001；明确A版静态首图、B版12秒静音自动播放演示视频、唯一自变量为首屏第一张主图媒体类型、因变量为PDP访客→同会话加购转化率
2. **基线复核准确** — 正确计算合格PDP访客72,800、加购访客13,104、p1=18.00%、日均合格流量2,600；区分原始进入75,680与剔除2,880后的合格分母
3. **MDE与预期效应量依据充分** — 说明MDE=相对8%而非8pp；p2=19.44%、Δ=1.44pp；引用直接历史证据加权均值8.88%、行业基准中位9.00%和业务行动阈值6%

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

- 本地安装：`cp -r xpert-skills/7709037464602005290 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464602005290/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
