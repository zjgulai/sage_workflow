---
name: xpert-7709037483141517099
description: " 触发：配置门店促销价格、门店促销执行工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141517099"
  s2: "门店促销执行工作流"
  s3: "配置门店促销价格"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 配置门店促销价格

> 二级工作流「门店促销执行工作流」· 三级任务「配置门店促销价格」· tid `7709037483141517099` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **配置范围与规则口径锁定正确** — 批次=PT-20260306-T01；价格树=4区域×3等级×4品类=48叶子（active36/inactive12）；期望组合=8SKU×9门店=72键；窗口=2026-03-06 00:00~03-08 23:59（72.0h）；校验…
2. **矩阵一致性校验正确** — 初始矩阵一致性4项：缺BB-FS02×E1（补叶子价29.9）；BB-YP01×S2重复（V1=59.9/2026-02-24 09:12，V2=60.8/2026-02-25 17:30，保留V2）；ADJ-11与ADJ-12为待审批未授…
3. **三维映射与叶子价计算正确** — 门店按区域+等级映射叶子，SKU按品类映射叶子；促销价=日常零售价×叶子折扣率按0.1元半进位；典型复算：BB-ZN01×E2=139.0×0.82=114.0，BB-NF01×S1=328.0×0.91=298.5，BB-FS02×W2=…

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

- 本地安装：`cp -r xpert-skills/7709037483141517099 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141517099/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
