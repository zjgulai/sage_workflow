---
name: xpert-7709037473922682687
description: "商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。 触发：采集商品基础属性、商品主数据维护工作流、商品主数据专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922682687"
  s2: "商品主数据维护工作流"
  s3: "采集商品基础属性"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 采集商品基础属性

> 二级工作流「商品主数据维护工作流」· 三级任务「采集商品基础属性」· tid `7709037473922682687` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验口径与范围完整** — 覆盖24个SKU、6个一级类目、370个模板槽位、250个证据要求槽位、34个已触发条件必填槽位与105条证据登记，且按EV-01~08逐项执行
2. **必填属性缺失识别正确** — 完整识别3项EV-01 P0：NB-M052皮肤刺激报告编号、WS-L200生产许可证编号、CL-H002纺织品检测报告编号
3. **条件必填触发判定正确** — 正确说明34个已触发条件槽位，并识别7项EV-02 P0：FW-120S低敏、FM-E150电气安全、SS-S50 SPF、WS-I300中文标签、TY-M060磁通量、CL-R066 GOTS、HT-T102临床评价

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

- 本地安装：`cp -r xpert-skills/7709037473922682687 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922682687/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
