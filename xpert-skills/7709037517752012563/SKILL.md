---
name: xpert-7709037517752012563
description: " 触发：分配部门经营指标、经营目标与绩效复盘工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517752012563"
  s2: "经营目标与绩效复盘工作流"
  s3: "分配部门经营指标"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 分配部门经营指标

> 二级工作流「经营目标与绩效复盘工作流」· 三级任务「分配部门经营指标」· tid `7709037517752012563` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **净销售基线桥接与镜像剔除正确** — 有效净销售=毛额-退款-取消-镜像重复；七站点折算基线816,468,000.00元，EU镜像行净额0
2. **预算汇率方向与统一折算正确** — 汇率CNY/本币：USD7.180000、EUR7.920000、MXN0.305000；先本币净销售乘汇率
3. **成熟度权重与区域目标池实算正确** — 目标池=Σ(区域基线×汇率×权重)=CNY 884,830,080.00；US318,792,000.00、EU280,558,080.00、MX285,480,000.00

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

- 本地安装：`cp -r xpert-skills/7709037517752012563 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517752012563/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
