---
name: xpert-7709037506008026916
description: "媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。 触发：记录媒体沟通结果、媒体关系工作流、PR专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506008026916"
  s2: "媒体关系工作流"
  s3: "记录媒体沟通结果"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 记录媒体沟通结果

> 二级工作流「媒体关系工作流」· 三级任务「记录媒体沟通结果」· tid `7709037506008026916` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件03 REC-01~11为准：必填6项=沟通日期/沟通形式/机构/沟通主题/结果摘要/沟通结果；去重窗口=同一（机构+联系人+主题前8字）内日期差≤3天链式合并；节点窗口=双11（10-15~11-14）/黑五（11-15~12-06…
2. **机构与联系人归一正确** — 机构：32家中30家按正式名/简称/别名匹配（宝宝树→N01、36Kr→N13、亿邦→N18、ELLE→N09、晚点→N28、母婴健康报→N31、都市生活周刊→N32等）；爸爸亲子坊/CBME中国孕婴童展组委会→未建档。联系人：11条有效记…
3. **去重合并正确** — 7组72小时窗口内重复合并：QR-007+008、QR-010+011、QR-012+013、QR-022+024+028、QR-029+030、QR-039+040、QR-048+050；合并取最早日期、形式取最早、结果取优先级最高、摘要…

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

- 本地安装：`cp -r xpert-skills/7709037506008026916 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506008026916/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
