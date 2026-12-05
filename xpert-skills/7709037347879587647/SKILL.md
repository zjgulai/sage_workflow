---
name: xpert-7709037347879587647
description: "商品下架与召回协同工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品下架与召回从事件触发、双线分流、范围识别、渠道协同到执行闭环的全链路质量门禁。 触发：识别商品下架范围、商品下架与召回协同工作流、商品安全专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037347879587647"
  s2: "商品下架与召回协同工作流"
  s3: "识别商品下架范围"
  experts: ["AGT-020", "AGT-017"]
  source: xpert-answer-pack
---
# 识别商品下架范围

> 二级工作流「商品下架与召回协同工作流」· 三级任务「识别商品下架范围」· tid `7709037347879587647` · 隶属专家 AGT-020, AGT-017 · 状态 ready

## 技能说明

商品下架与召回协同工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品下架与召回从事件触发、双线分流、范围识别、渠道协同到执行闭环的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **层1同批次锁定正确** — 按投诉批次喷码锁定3批：PD-251110-L2、PD-251112-L2、PD-251114-L2（NB-DB02），全部召回级；依据实物喷码与ERP批次号而非生产日期窗口推断
2. **层2产线窗口圈定正确** — L2产线污染窗口2025-11-10~11-16内共7批（含11-16白班批PD-251116-L2在窗口内），扣除层1后增量4批：PD-251111-L2、PD-251113-L2、PD-251115-L2、PD-251116-L2
3. **层3供应商关联圈定正确** — 按ERP领料映射圈定领用NW-2510/NW-2512的全部生产批次7批（跨L1/L2/L3），扣除已命中4批后增量3批：PD-251109-L1、PD-251113-L1、PD-251115-L3，均召回级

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

- 本地安装：`cp -r xpert-skills/7709037347879587647 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037347879587647/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
