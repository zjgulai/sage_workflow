---
name: xpert-7709037445800054582
description: "商家分层经营工作流是「商家运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"双11大促启动前商家池健康诊断\"启动，编排原子Skill并交付\"形成可复算、可分层、可执行的商家增长瓶颈诊断报告\"。 触发：诊断商家增长瓶颈、商家分层经营工作流、商家运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037445800054582"
  s2: "商家分层经营工作流"
  s3: "诊断商家增长瓶颈"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 诊断商家增长瓶颈

> 二级工作流「商家分层经营工作流」· 三级任务「诊断商家增长瓶颈」· tid `7709037445800054582` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家分层经营工作流是「商家运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"双11大促启动前商家池健康诊断"启动，编排原子Skill并交付"形成可复算、可分层、可执行的商家增长瓶颈诊断报告"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **DIAG-02 原始指标复算与加权汇总口径准确** — 24家商家动销SKU率/CTR/CVR/自然流量占比/30天复购率/AOV/新客退款率/访问深度全部从附件02原始计数精确复算；全池加权口径：GMV ¥1,391,260.00、动销52.3%、CTR 3.92%、CVR 12.5%、自然3…
2. **DIAG-03 冷启四层分层判定与核心边界处理正确** — 严格执行先红线拦截再经营门槛分层：L1 5家（M-101/102/107/112/118，GMV ¥579,760.00/41.7%）、L2 9家（GMV ¥426,600.00/30.7%）、L3 6家（GMV ¥106,000.00/7…
3. **DIAG-04 合规扣分核算与红线一票冻结准确** — 在售合规分严格由100-附件01逐笔扣分核算（全池均值85.8分）；准确识别4家红线转L4并禁用扶持：M-104（奶粉效期投诉4次≥3且合规分68）、M-122（访问深度1.18<1.35+退款31.3%≥25%+同IP25.0%≥20%刷…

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

- 本地安装：`cp -r xpert-skills/7709037445800054582 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037445800054582/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
