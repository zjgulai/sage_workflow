---
name: xpert-7709037484982652726
description: " 触发：识别跨仓调拨机会、库存分配与调拨工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484982652726"
  s2: "库存分配与调拨工作流"
  s3: "识别跨仓调拨机会"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 识别跨仓调拨机会

> 二级工作流「库存分配与调拨工作流」· 三级任务「识别跨仓调拨机会」· tid `7709037484982652726` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **扫描范围与输入口径完整性** — 正确识别扫描基准日2026-04-06、扫描窗口14天、6仓×8SKU共48行；逐行使用在架、预留、质检冻结、在途入库、日均需求、箱规、单位成本和安全库存天数建立索引，不遗漏、不重复、不串仓串品。
2. **库存水位计算与三态划分准确性** — 正确执行可用库存、扫描期需求、安全库存、目标库存、覆盖天数、缺口件、冗余件计算；识别缺口行19行、冗余行16行、平衡行13行，缺口总量6,347件、冗余总量7,590件。
3. **箱规取整与缺口冗余配对闭合** — 正确执行缺口向上取整、冗余向下取整，形成缺口需求箱595箱、可释放箱690箱；19个缺口行中足额配对9个、部分配对2个、未配对8个，已配对374箱、未配对221箱。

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

- 本地安装：`cp -r xpert-skills/7709037484982652726 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484982652726/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
