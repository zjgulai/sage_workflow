---
name: xpert-7709037477775937316
description: " 触发：创建采购订单草稿、采购订单管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477775937316"
  s2: "采购订单管理工作流"
  s3: "创建采购订单草稿"
  experts: ["AGT-015"]
  source: xpert-answer-pack
---
# 创建采购订单草稿

> 二级工作流「采购订单管理工作流」· 三级任务「创建采购订单草稿」· tid `7709037477775937316` · 隶属专家 AGT-015 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **采购需求范围识别与转换闭合** — 正确识别本批为常规补货采购，不含大促备货、新品首发或紧急插单；覆盖72行采购需求、12个SKU、4个收货仓、两个到货波次，逐行保留需求行号、仓库、SKU、数量、到货日期、申请人和成本中心。
2. **供应商准入与候选报价有效性核验** — 对24行候选报价逐行核验供应商准入状态、品类资质、报价有效期、合同覆盖和币种；正确识别合格候选18行、排除6行，其中3行待准入、1行单纯过期、1行单纯资质缺失、1行资质缺失且过期。
3. **有效比价与价差带择优执行** — 正确计算有效比价成本=未税单价+物流分摊-返利抵扣；先取合格候选最低有效价，最低有效价1%价差带内有多家时选择综合评分最高者。BB-CR-001、BB-FD-001、BB-AP-001三SKU必须由价差带规则选中高分供应商。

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

- 本地安装：`cp -r xpert-skills/7709037477775937316 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477775937316/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
