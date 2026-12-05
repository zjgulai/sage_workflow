---
name: xpert-7709037470616571689
description: " 触发：优化履约网络布局、履约网络规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470616571689"
  s2: "履约网络规划工作流"
  s3: "优化履约网络布局"
  experts: ["AGT-020", "AGT-016"]
  source: xpert-answer-pack
---
# 优化履约网络布局

> 二级工作流「履约网络规划工作流」· 三级任务「优化履约网络布局」· tid `7709037470616571689` · 隶属专家 AGT-020, AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **需求范围与基线索引完整性** — 正确识别西南/华中18个需求节点、月订单总量62,000单、现有仓网48h覆盖22,500单、未覆盖39,500单；逐节点使用节点编号、城市、省份、区域、当前履约仓、时效、成本和贡献建立索引，无遗漏、无重复、无串项。
2. **候选城市与输入参数完整性** — 正确建立成都、重庆、昆明、武汉、长沙、郑州6个互斥候选城市输入台账，逐项使用可租面积、租金、固定运营、装修投入、设备投入、系统投入、启动储备、3PL报价商数、全国型3PL数和峰值产能。
3. **覆盖增量与重叠抵扣复算** — 正确按48h口径计算每个候选城市原始覆盖、增量覆盖和重叠抵扣；成都原始覆盖33,200单、重叠抵扣3,900单、增量覆盖29,300单，推荐后48h覆盖51,800单；武汉原始覆盖40,200单、重叠抵扣18,600单、增量覆盖21,600…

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

- 本地安装：`cp -r xpert-skills/7709037470616571689 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470616571689/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
