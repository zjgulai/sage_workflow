---
name: xpert-7709037446130667305
description: "媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。 触发：监控媒体报道倾向、媒体关系工作流、PR专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130667305"
  s2: "媒体关系工作流"
  s3: "监控媒体报道倾向"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 监控媒体报道倾向

> 二级工作流「媒体关系工作流」· 三级任务「监控媒体报道倾向」· tid `7709037446130667305` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件03 MON-01~09为准：处理顺序=商业合作剔除→双窗口/窗口间/必填判定→媒体归一→窗口内转载去重→倾向判定→曝光估算→统计与双窗口对比；窗口A圣诞季2025-12-15~12-25（11天）、窗口B年货节预热2026-01-1…
2. **商业合作与窗口剔除正确** — 商业合作6条（PR-091/092/093/094/095/096，标题含【特约/赞助/推广/带货】标识）剔除并单独统计6篇/151.0万；窗口间4条（PR-097~100，2025-12-26~2026-01-09空档期）、缺日期待补全3…
3. **倾向判定正确（无体裁豁免）** — 按MON-03规则（负面优先→正面→中性，否定前缀豁免，无体裁豁免）：合计正面28/中性46/负面9（分母83，占比33.7%/55.4%/10.8%）；分窗口A正面14/中性21/负面4、B正面14/中性25/负面5；采集标签不一致19条…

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

- 本地安装：`cp -r xpert-skills/7709037446130667305 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130667305/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
