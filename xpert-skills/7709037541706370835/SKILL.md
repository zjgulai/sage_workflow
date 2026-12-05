---
name: xpert-7709037541706370835
description: "媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。 触发：匹配媒体沟通对象、媒体关系工作流、PR专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541706370835"
  s2: "媒体关系工作流"
  s3: "匹配媒体沟通对象"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 匹配媒体沟通对象

> 二级工作流「媒体关系工作流」· 三级任务「匹配媒体沟通对象」· tid `7709037541706370835` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件05 CRI-01~08为准：处理顺序=全库评估30家（不按媒体类型准入）→NEX硬判定→危机信号→危机分→三档→排序→预算→联系人；基准日2025-11-25；三档=必须触达24h/可延后72h/不触达本周期；母婴受众标签集与事件议…
2. **不触达硬判定（NEX）正确** — NEX合计10家：受限口径5(M03/M12/M22/M23/M30)+已失效2(M06/M19)+婉拒≤60天1(M08,20天)+正面已刊发≤14天1(M02,公告转载11-24)+已约稿1(M15)；判定按a→e取首个命中；边界M29…
3. **危机信号读取正确** — 未回应问询7家(M04/M07/M09/M16/M21/M25/M27)、已回应2家(M20/M26)、负面报道4家(M01/M13/M17/M28)、中性6家(M05/M14/M18/M20/M24/M26)、正面1家(M02已NEX)；…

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

- 本地安装：`cp -r xpert-skills/7709037541706370835 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541706370835/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
