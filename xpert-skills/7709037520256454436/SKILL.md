---
name: xpert-7709037520256454436
description: " 触发：收集供应商准入材料、供应商准入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520256454436"
  s2: "供应商准入工作流"
  s3: "收集供应商准入材料"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 收集供应商准入材料

> 二级工作流「供应商准入工作流」· 三级任务「收集供应商准入材料」· tid `7709037520256454436` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **境内外证照对照矩阵完整** — 覆盖3家供应商27项材料，区分24项评审会必填与3项原产地证出运联动；逐项列明境外注册证/生产许可/体系证书/检测报告/FSC/标签或规格资料与境内GACC注册、NMPA备案、GB 31701核验、中文标签审核、海关申报、主数据KYC的对应…
2. **材料完整性与字段级校验正确** — 计算并说明源文件已收14/24=58.3%、可直接归档5/24=20.8%；19项待动作拆分为缺失补齐10项、有效期风险5项、翻译认证2项、字段/翻译修正2项；字段核验覆盖人名、地址、证号、日期、产品名、许可范围等
3. **翻译一致性核验方案可执行** — 明确23件需翻译、98个计费页、评审会范围95页、150个关键字段；翻译件加盖翻译专用章；按原文—译文回译核验关键字段；7项缺陷中5项阻塞未关闭不得归档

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

- 本地安装：`cp -r xpert-skills/7709037520256454436 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520256454436/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
