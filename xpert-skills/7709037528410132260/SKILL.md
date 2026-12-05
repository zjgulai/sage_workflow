---
name: xpert-7709037528410132260
description: "销售与运营计划工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖需求预测接收、供给能力归集、供需平衡测算、缺口补货建议与计划汇总输出的完整S&OP链路。 触发：汇总供应能力计划、销售与运营计划工作流、供应链计划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528410132260"
  s2: "销售与运营计划工作流"
  s3: "汇总供应能力计划"
  experts: ["AGT-016", "AGT-025"]
  source: xpert-answer-pack
---
# 汇总供应能力计划

> 二级工作流「销售与运营计划工作流」· 三级任务「汇总供应能力计划」· tid `7709037528410132260` · 隶属专家 AGT-016, AGT-025 · 状态 ready

## 技能说明

销售与运营计划工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖需求预测接收、供给能力归集、供需平衡测算、缺口补货建议与计划汇总输出的完整S&OP链路。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **H1分SKU供应能力归集完整正确** — 12个SKU全覆盖且区分老品8个、新品4个；三渠道月产能上限逐SKU归集，常态月度供给上限合计387,600件=自有200,100+外协116,000+采购71,500；新品上市前月份不在售不排产
2. **月度滚动供需核算正确** — 60行SKU×在售月核算全部正确：老品8×6月=48行、新品上市后月份=12行；H1需求预测合计1,831,880件、有效供给合计1,931,346件、综合覆盖率105.429722%；春节月自有产能按停工天数折减并ROUND取整
3. **覆盖率分级与缺口识别正确** — 月度四档分布正确：供给充足17个月、供给可控25个月、供给偏紧10个月、供给缺口8个月；严重缺口月为SK-01/SK-02/SK-05的2026-02、SK-09的2026-06、SK-11的2026-05/06、SK-12的2026-05…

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

- 本地安装：`cp -r xpert-skills/7709037528410132260 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528410132260/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
