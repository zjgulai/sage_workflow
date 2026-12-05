---
name: xpert-7709037405282864950
description: "本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。 触发：配置商家配送范围、本地供给运营工作流、本地供给运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037405282864950"
  s2: "本地供给运营工作流"
  s3: "配置商家配送范围"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 配置商家配送范围

> 二级工作流「本地供给运营工作流」· 三级任务「配置商家配送范围」· tid `7709037405282864950` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三档围栏与圈层判定** — 按CIR-02/03：网格归属=质心最近商圈中心欧氏距离，圈层按归属距离≤3/≤5/≤8/>8km分档为L1=6/L2=10/L3=6/L0=2；商家入圈=门店至商圈中心≤8km+签约圈层覆盖
2. **重叠消解排序执行** — 17个多候选网格主责按CIR-05排序键（商家-网格质心距离km升序→层级头部>成长>新店→履约评分降序→编号升序）确定：如G01→M03(0.46km)、G05→M06(0.50km)、G22→M20(2.02km)
3. **网格分配结果准确** — 21个已分配网格主责/备选与CIR贪心结果一致：G09→M08独撑（仅1家合格）、G18→M12主+M02备（M13容量顺延）、G04未分配、17个网格有备选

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

- 本地安装：`cp -r xpert-skills/7709037405282864950 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037405282864950/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
