---
name: xpert-7709037461356285737
description: "商家分层经营工作流是「商家运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"双11大促启动前商家池健康诊断\"启动，编排原子Skill并交付\"形成可复算、可分层、可执行的商家增长瓶颈诊断报告\"。 触发：诊断商家增长瓶颈、商家分层经营工作流、商家运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461356285737"
  s2: "商家分层经营工作流"
  s3: "诊断商家增长瓶颈"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 诊断商家增长瓶颈

> 二级工作流「商家分层经营工作流」· 三级任务「诊断商家增长瓶颈」· tid `7709037461356285737` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家分层经营工作流是「商家运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"双11大促启动前商家池健康诊断"启动，编排原子Skill并交付"形成可复算、可分层、可执行的商家增长瓶颈诊断报告"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **PRM-01基础与大促核心指标复算口径正确** — 正确聚合附件01/02共560行日流水并关联附件02/03计数，复算全池日常14天GMV ¥18,850,000.00、双11总GMV ¥47,618,720.00、加权爆发系数2.53x、毛利率33.1%→26.8%(-6.3pp)、直播…
2. **PRM-05合规红线熔断与黄牌边界判定正确** — 准确识别4家一票熔断P-D商家：MB-P04(H1先涨后降:+22%/12单)、MB-P09(H2虚假发货:空转4.10%+空包=是)、MB-P14(H3超卖强退:210单/3.50%)、MB-P19(H1+H2双红线:+18%/8单+空转…
3. **PRM-02大促四档分层判定与执行顺序正确** — 严格执行「先合规熔断、再经营分层」顺序，输出P-S 4家(MB-P01/05/07/13)、P-A 6家(MB-P02/06/10/11/16/20)、P-B 6家(MB-P03/08/12/15/17/18)、P-D 4家(MB-P04/…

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

- 本地安装：`cp -r xpert-skills/7709037461356285737 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461356285737/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
