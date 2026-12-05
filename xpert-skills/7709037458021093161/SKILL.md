---
name: xpert-7709037458021093161
description: "本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。 触发：分析区域供给缺口、本地供给运营工作流、本地供给运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458021093161"
  s2: "本地供给运营工作流"
  s3: "分析区域供给缺口"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 分析区域供给缺口

> 二级工作流「本地供给运营工作流」· 三级任务「分析区域供给缺口」· tid `7709037458021093161` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估口径执行完整性** — 按DG-01~03口径：需求=附件01近30天（2025-12-16~2026-01-14）网格×品类日均DHI、可分配供给=Σ在营商家品类日能力÷可履约网格数（等分）、可履约=同站+半径覆盖且品类在售（空白品类=0）、供需比=供给÷需求
2. **热力分级准确** — 72单元按DG-04分级与golden一致：红·严重缺口15格（OW-04全6格、OW-03全6格≤0.54、PD-04·玩具0.00/孕产0.33、PD-03·玩具0.69）、橙·缺口11格、黄·紧张14格、绿·充足32格；供给=0视为红
3. **缺口优先级排序** — 优先级分=需求×max(0,1.2-供需比)排序正确：Top5=OW-04·纸尿裤259.2/OW-04·奶粉辅食199.2/OW-03·纸尿裤158.0/OW-03·孕产134.4/OW-03·奶粉辅食121.2，26个缺口单元分数与go…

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

- 本地安装：`cp -r xpert-skills/7709037458021093161 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458021093161/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
