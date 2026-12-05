---
name: xpert-7709037446131273513
description: "客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户咨询接收、意图识别、规则匹配、升级路由与答复闭环的全链路管理。 触发：升级复杂客户问题、客户咨询处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446131273513"
  s2: "客户咨询处理工作流"
  s3: "升级复杂客户问题"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 升级复杂客户问题

> 二级工作流「客户咨询处理工作流」· 三级任务「升级复杂客户问题」· tid `7709037446131273513` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户咨询接收、意图识别、规则匹配、升级路由与答复闭环的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **红线触发完整执行** — 对60笔工单逐票执行RL-01/02/03红线条款判定：食品安全（婴幼儿食品类目+异物/变质/异味/结块/食用后不适）×4、人身伤害就医×2、监管舆情（12315/律师函/媒体曝光/社交曝光≥5万）×4，L3共9笔全部判出
2. **升级触发完整执行** — 对60笔工单逐票执行UP-01~06判定：大额≥¥2000×6、重复投诉≥3×6、超时风险×5、差评恶化×5、平台介入×4、高额索赔×5，L2共23笔
3. **级别合成正确** — 命中任一红线→L3、否则命中任一升级触发→L2、否则L1；级别取最高不叠加：MD-20251113-007双红线+UP-06仍为L3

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

- 本地安装：`cp -r xpert-skills/7709037446131273513 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446131273513/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
