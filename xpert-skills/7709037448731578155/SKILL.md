---
name: xpert-7709037448731578155
description: "本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。 触发：监控商家在线状态、本地供给运营工作流、本地供给运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448731578155"
  s2: "本地供给运营工作流"
  s3: "监控商家在线状态"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 监控商家在线状态

> 二级工作流「本地供给运营工作流」· 三级任务「监控商家在线状态」· tid `7709037448731578155` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **在线率与接单率口径执行正确** — 按MON-01/02/05/10口径：应在线=960min/商家日（分母34,560min）、时段在线率=时段在线min÷30、日在线率=Σ在线min÷960=34,150÷34,560=98.8%、时段在线率<50%暂停派单（派单=0不计…
2. **日级评级分级准确** — 36家评级与MON-06阈值一致：A级24家、B级4家、C级3家、D级5家；D级判定含'单次连续离线≥60min直判D'规则（NY-03/04/05在线率93.8%、PH-02 90.6%、LA-06 93.8%均因此判D而非B）
3. **D级商家识别与归因完整** — 识别全部5家D级：NY-03/04/05（E1区域光缆故障，离线60min）、PH-02（E2门店断电UPS切换失败，离线90min）、LA-06（店员误操作提前闭店，离线60min），并按MON-09给出暂停新派单+次日复评处置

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

- 本地安装：`cp -r xpert-skills/7709037448731578155 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448731578155/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
