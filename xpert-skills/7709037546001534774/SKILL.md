---
name: xpert-7709037546001534774
description: "门店排班与工时工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店分时客流预测、员工可用时段核验、排班编制与劳动规则合规检查的全周期管理。 触发：核验员工可用时段、门店排班与工时工作流、门店排班专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037546001534774"
  s2: "门店排班与工时工作流"
  s3: "核验员工可用时段"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 核验员工可用时段

> 二级工作流「门店排班与工时工作流」· 三级任务「核验员工可用时段」· tid `7709037546001534774` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

门店排班与工时工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店分时客流预测、员工可用时段核验、排班编制与劳动规则合规检查的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **申报完整性三分类准确** — 52名员工互斥划分：完整申报32人（61.5%）、部分申报15人（28.8%，缺报6人+含无效窗9人）、未提交5人（9.6%：E-007/018/031/041/051），合计=52人且已提交47人（90.4%）
2. **无效窗口五类判定完整** — 对223条可排班记录准确检出9条无效窗口（有效率214/223=96.0%），完整命中W1~W5：W1起止倒挂/零时长2条（E-008/E-030）、W2格式缺失1条（E-019）、W3过短碎片<3h 2条（E-023/E-050）、W4越…
3. **未提交不计覆盖严格执行** — 5名未提交员工（E-007/018/031/041/051）及6名部分申报员工缺报的具体日期（如E-006 01-25、E-012 01-24~25、E-017 01-23~25、E-042 01-22~24等）一律按可用=0处理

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

- 本地安装：`cp -r xpert-skills/7709037546001534774 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037546001534774/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
