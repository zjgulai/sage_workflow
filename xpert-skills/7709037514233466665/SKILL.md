---
name: xpert-7709037514233466665
description: "单位经济性分析工作流是「经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖单位经济指标口径定义、分渠道/分客群价值测算、获客成本对比与预算决策支持的全流程分析。 触发：计算客户终身价值、单位经济性分析工作流、经营分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233466665"
  s2: "单位经济性分析工作流"
  s3: "计算客户终身价值"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 计算客户终身价值

> 二级工作流「单位经济性分析工作流」· 三级任务「计算客户终身价值」· tid `7709037514233466665` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

单位经济性分析工作流是「经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖单位经济指标口径定义、分渠道/分客群价值测算、获客成本对比与预算决策支持的全流程分析。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **360行月度CM1/CM2口径核算准确** — 联立附件02 360行原始流水与附件01 B1~B6参数逐月核算Net_Rev、CM1与履约后CM2；全盘24M净营收¥20,739,595.00、CM1 ¥11,207,684.68、CM2 ¥8,374,981.48
2. **WACC 10.0%现金流折现与名义/PV双口径对比正确** — 严格按DF_m=1/(1+0.10)^(m/12)（m=1..24）计算PV-CLV；全盘名义CLV ¥565.88/客 vs PV-CLV ¥522.12/客（折现削减-¥43.76/-7.73%）
3. **留存复购、跨品类跃升与C5毕业断崖建模清晰** — 显式量化C1产后M3→M6留存反弹（C1-S1 29.9%→46.0%）、B2(¥44.65)→B3(¥95.47)→B4(¥165.39)单均CM2跃升及C5 3-6岁M10~M24自然毕业悬崖（M12留存3.4%、M24仅0.5%）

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

- 本地安装：`cp -r xpert-skills/7709037514233466665 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233466665/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
