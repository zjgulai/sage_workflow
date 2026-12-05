---
name: xpert-7709037519274463012
description: "本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。 触发：监控商家在线状态、本地供给运营工作流、本地供给运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274463012"
  s2: "本地供给运营工作流"
  s3: "监控商家在线状态"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 监控商家在线状态

> 二级工作流「本地供给运营工作流」· 三级任务「监控商家在线状态」· tid `7709037519274463012` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

本地供给运营工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖本地商家/前置仓网络的入驻配置、在线状态监控、区域供需缺口分析与配送范围治理等原子Skill，交付「可度量、可归因、可干预的本地履约供给结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **考核基准与分母口径** — 按CSP-01/02/04：应在线1440min−维护豁免30min=考核基准1410min/日；月承诺履约率=1−Σ考核缺口÷(标签生效日数×1410)，HZ-23分母=13×1410、HZ-24=6×1410
2. **报备有效性判定** — 8条报备核验正确：有效6条（R-01/02/03/05/07/08）抵扣合计1,050min；R-06提前仅10h<24h无效；R-04为HZ-17月第4次超3次上限无效；R-05报备360min单次上限只抵240min
3. **平台故障豁免适用** — F-01(11-12 02:00-05:00)按CSP-10豁免当日夜间离线≤180min，豁免合计1,135min；HZ-13豁后95.1%压线A级（无豁免94.7%为B级），HZ-22豁后当日缺口仍520min计失联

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

- 本地安装：`cp -r xpert-skills/7709037519274463012 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274463012/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
