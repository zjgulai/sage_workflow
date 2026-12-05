---
name: xpert-7709037488170241828
description: "零售损耗与防损工作流是「门店与库存」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存损耗事件归集、分类计价、损耗率核算、根因归因到整改建议输出的全链路质量门禁。 触发：调查商品损耗原因、零售损耗与防损工作流、库存损耗分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170241828"
  s2: "零售损耗与防损工作流"
  s3: "调查商品损耗原因"
  experts: ["AGT-017", "AGT-018"]
  source: xpert-answer-pack
---
# 调查商品损耗原因

> 二级工作流「零售损耗与防损工作流」· 三级任务「调查商品损耗原因」· tid `7709037488170241828` · 隶属专家 AGT-017, AGT-018 · 状态 ready

## 技能说明

零售损耗与防损工作流是「门店与库存」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存损耗事件归集、分类计价、损耗率核算、根因归因到整改建议输出的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **损耗事件归集与分类完整** — 71条事件逐条归集并按单元/品类/损耗类型分类；登记状态分已确认57条、待核实14条；登记损耗金额=数量×单位成本复算，合计208036.00元
2. **待核实记录归类规则适用正确** — 14条待核实记录逐条复核：差异说明非空→非损耗4条；证据完整且责任确认→确认损耗7条；其余→继续核实3条；确认损耗计入并按复核归因建议归因
3. **计入口径与金额勾稽闭合** — 计入=已确认57+确认损耗7=64条，计入损耗金额197541.00元；剔除非损耗+继续核实登记金额10495.00元；登记208036.00-计入197541.00=10495.00，桥接差0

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

- 本地安装：`cp -r xpert-skills/7709037488170241828 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170241828/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
