---
name: xpert-7709037455093534507
description: "商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。 触发：配置商家风险限制、商家风险治理工作流、平台风控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037455093534507"
  s2: "商家风险治理工作流"
  s3: "配置商家风险限制"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 配置商家风险限制

> 二级工作流「商家风险治理工作流」· 三级任务「配置商家风险限制」· tid `7709037455093534507` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **复审范围与到期口径正确** — 明确候选28件、到期纳入24件、未到期排除4件；说明到期判定=复审到期日≤2025-11-24；计数闭合28=24+4，后续占比分母=24
2. **复审综合分公式与类目场景叠加正确** — 正确使用基础分=证据35%+整改45%+协同20%，风险扣分=轻微复发×4+严重复发×25+投诉率超1.0部分×4+退款率超6.0部分×1.5，再叠加类目高−3/中0/低+2与场景直播/跨境−2、秒杀−1、标准0；关键分至少包括RC-001…
3. **三去向最终分布与案件归属正确** — 最终解除10/降档8/维持6，闭合24=10+8+6；解除名单含RC-001/002/003/004/005/006/007/010/011/012，降档含RC-008/009/013/014/015/016/021/022，维持含RC-0…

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

- 本地安装：`cp -r xpert-skills/7709037455093534507 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037455093534507/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
