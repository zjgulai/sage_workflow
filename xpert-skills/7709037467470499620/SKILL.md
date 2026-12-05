---
name: xpert-7709037467470499620
description: " 触发：执行商品渠道下架、商品下架与召回协同工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467470499620"
  s2: "商品下架与召回协同工作流"
  s3: "执行商品渠道下架"
  experts: ["AGT-020", "AGT-017"]
  source: xpert-answer-pack
---
# 执行商品渠道下架

> 二级工作流「商品下架与召回协同工作流」· 三级任务「执行商品渠道下架」· tid `7709037467470499620` · 隶属专家 AGT-020, AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **执行令要素与下架范围引用正确** — 正确引用执行令DELIST-2026-0117、审批单APP-2026-0031（监管责令召回级）、T+0=2026-01-17 12:00；下架范围12 SKU按圈定层级正确分组：DB02批次4款、DB03同供应商SUP-07 3款、DB…
2. **渠道矩阵与链接台账核对正确** — 在售链接62条=自营36（12 SKU×3前端）+天猫14（12单品+2组合装）+京东12；门店POS拦截对象86家（含8家无货店，防再进货仍须下发拦截规则）
3. **线上一轮核验结果与残余定位正确** — T+2h=14:00一轮核验：60/62条达标=96.8%；残余2条正确定位——TM-COMBO-01聚划算会场资源位缓存、JD-DB02-M京东PLUS频道页缓存镜像；判定为缓存类残余事件（CHK-07管辖）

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

- 本地安装：`cp -r xpert-skills/7709037467470499620 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467470499620/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
