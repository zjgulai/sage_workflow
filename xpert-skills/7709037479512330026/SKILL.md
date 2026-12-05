---
name: xpert-7709037479512330026
description: "关务与贸易合规工作流是「合规与关务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"在途货物清关状态需跟踪或海关查验/扣留事件触发\"启动，编排原子Skill并交付\"形成可审计的海关放行状态跟踪与异常处置结论\"。 触发：跟踪海关放行状态、关务与贸易合规工作流、关务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479512330026"
  s2: "关务与贸易合规工作流"
  s3: "跟踪海关放行状态"
  experts: ["AGT-019", "AGT-044"]
  source: xpert-answer-pack
---
# 跟踪海关放行状态

> 二级工作流「关务与贸易合规工作流」· 三级任务「跟踪海关放行状态」· tid `7709037479512330026` · 隶属专家 AGT-019, AGT-044 · 状态 ready

## 技能说明

关务与贸易合规工作流是「合规与关务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"在途货物清关状态需跟踪或海关查验/扣留事件触发"启动，编排原子Skill并交付"形成可审计的海关放行状态跟踪与异常处置结论"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件04 RC-01~07为准：基准日2026-01-12；13票在途全量处理；工作日=周一至周五含端点；USD口径；双窗口需到货口径（SG仓首波01-23/KL仓首波01-26/空运返场02-08）；3条线路（SG海运/MY海运/MY空…
2. **RC-01三态状态判定完整** — 对13票逐票判定清关状态三态并给出正常/关注/异常分级：已放行5票=正常，查验中4票按工作日数分正常时限内(P2)与超期(P1)，扣留4票=异常
3. **查验超期判定正确** — 对4票查验中票计算申报日至基准日工作日数：SG-02=6wd、MY-04=10wd>4wd判异常P1超期；SG-05=3wd、MY-05=4wd≤4wd判关注P2（MY-05恰达时限上限为边界案例）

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

- 本地安装：`cp -r xpert-skills/7709037479512330026 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479512330026/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
