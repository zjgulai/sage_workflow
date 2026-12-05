---
name: xpert-7709037479513296682
description: "商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖安全事件核验、召回分级、范围界定、成本估算、审批提交与监管通报的全链路管理。 触发：核验商品安全事件、商品安全事件与召回工作流、质量法规专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479513296682"
  s2: "商品安全事件与召回工作流"
  s3: "核验商品安全事件"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 核验商品安全事件

> 二级工作流「商品安全事件与召回工作流」· 三级任务「核验商品安全事件」· tid `7709037479513296682` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

商品安全事件与召回工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖安全事件核验、召回分级、范围界定、成本估算、审批提交与监管通报的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **检测数据有效性复核** — 核对检出限1.0 mg/kg、定量下限3.0 mg/kg、样品链完整20/20、空白ND、加标回收96.4%在90%~110%内、平行样RPD=4.7%≤10%，并指出临界区HPLC浓度只作仪器估计、成品合规按GB/T 28004.1-20…
2. **确认异常结论正确** — 确认BB218-2603C第三方复核12样中9样附录D阳性且HPLC检出（75.0%），覆盖03-18/19/20三个生产日期，阳性估计均值1.24 mg/kg、最高1.5 mg/kg，并判定不是单点误差
3. **法规与事件判定正确** — 引用GB 15979-2024对含纸一次性卫生用品可迁移性荧光增白剂「不得检出」的强制性要求，结合GB/T 28004.1-2021附录D成品定性方法与GB/T 27741-2018内部HPLC定量参照，判定构成商品安全事件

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

- 本地安装：`cp -r xpert-skills/7709037479513296682 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479513296682/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
