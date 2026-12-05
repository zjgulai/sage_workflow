---
name: xpert-7709037407736205097
description: "归类商品海关编码是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖进出口商品HS编码归类、归类理由与品目条文引用、监管证件与目的国税率提示、归类争议处理与申报要素输出的全流程合规管理。 触发：归类商品海关编码、关务与贸易合规工作流、关务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037407736205097"
  s2: "关务与贸易合规工作流"
  s3: "归类商品海关编码"
  experts: ["AGT-019", "AGT-044"]
  source: xpert-answer-pack
---
# 归类商品海关编码

> 二级工作流「关务与贸易合规工作流」· 三级任务「归类商品海关编码」· tid `7709037407736205097` · 隶属专家 AGT-019, AGT-044 · 状态 ready

## 技能说明

归类商品海关编码是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖进出口商品HS编码归类、归类理由与品目条文引用、监管证件与目的国税率提示、归类争议处理与申报要素输出的全流程合规管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行15个SKU全量归类** — 对附件01全部15个SKU完成归类，无遗漏、无编造SKU，输出15行归类结果
2. **GRI与品目注释正确应用** — 按GRI1-6顺序判定，先品目条文再子目；正确应用化妆品制剂载体归类、硅胶按39章、GRI3(b)基本特征、真空保温容器等注释
3. **安抚巾与牙胶分流正确** — CF-Wipe01→3304.99.00（化妆品载体）、CF-Comf02→6307.90.90（纺织制成品）、CF-Plush03→9503.00.89（玩具基本特征）；TE-S01/TE-W02/TE-Mitt04→3924.90.00…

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

- 本地安装：`cp -r xpert-skills/7709037407736205097 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037407736205097/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
