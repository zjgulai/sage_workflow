---
name: xpert-7709037414815371050
description: " 触发：提交内容发布审核、商业内容审编发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037414815371050"
  s2: "商业内容审编发布工作流"
  s3: "提交内容发布审核"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 提交内容发布审核

> 二级工作流「商业内容审编发布工作流」· 三级任务「提交内容发布审核」· tid `7709037414815371050` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件03 REV-01~08为准：处理顺序=提交范围判定→素材齐备性核验→风险分级→审核链路由→预审意见整合→发布窗口核验；提交审核日2025-11-13、发布窗口2025-11-15~11-20、补齐时限2025-11-14 18:00…
2. **素材齐备性核验正确** — 按附件02 M1~M10适用条件逐条判定必备材料：BR-02缺M3数据来源证明（后台GMV截图未附）+M9法务预审记录（绝对化用语未送预审）→不齐备；BR-06缺M6达人授权协议佣金条款补充页→不齐备；其余13条齐备。齐备率=13/15=8…
3. **风险分级正确** — 高风险=含排名宣称/竞品对比/绝对化用语：BR-01（类目TOP1）、BR-04（同价位段轻便TOP）共2条；中风险=含经营数据宣称/达人合作/紧迫表述：BR-03/05/07/09/10/13/14/15共8条；低风险=无敏感要素：BR-…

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

- 本地安装：`cp -r xpert-skills/7709037414815371050 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037414815371050/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
