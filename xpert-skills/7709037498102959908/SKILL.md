---
name: xpert-7709037498102959908
description: "单位经济性分析工作流是「经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖单位经济指标口径定义、分渠道/分客群价值测算、获客成本对比与预算决策支持的全流程分析。 触发：计算客户终身价值、单位经济性分析工作流、经营分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498102959908"
  s2: "单位经济性分析工作流"
  s3: "计算客户终身价值"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 计算客户终身价值

> 二级工作流「单位经济性分析工作流」· 三级任务「计算客户终身价值」· tid `7709037498102959908` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

单位经济性分析工作流是「经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖单位经济指标口径定义、分渠道/分客群价值测算、获客成本对比与预算决策支持的全流程分析。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **新客去重、费用去噪与防双扣口径核对正确** — 依DOM-01/03剔除老客误归因861人得有效新客13,800人；剔除固定及老客费用¥616,000.00得有效纯媒介费¥1,345,100.00；主口径不把M1已冲减的首单补贴（¥590,200.00）重复计入CAC分母，并量化双扣错算…
2. **CAC四维结构拆分核算准确** — 逐队列与全盘算清纯媒介CAC（全盘¥97.47）、渠道拉新变动激励（总计¥243,900.00，单均¥17.67）、主口径标准CAC（全盘¥115.14）与含补贴广义CAC（全盘¥157.91），且标准CAC在15队列内精确复算（¥90~¥…
3. **M1~M12留存复购建模与跨品类升级贡献拆解完整** — 基于附件03共180行数据算清15队列月度留存率、活跃复购频次、M1首单CM2与M2~M12延续CM2，单列跨品类升级贡献及占比（全盘跨品类CM2 ¥1,929,517.30，占总CM2 ¥3,889,685.08的49.6%）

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

- 本地安装：`cp -r xpert-skills/7709037498102959908 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498102959908/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
