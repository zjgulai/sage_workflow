---
name: xpert-7709037509497392932
description: "归类商品海关编码是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖进出口商品HS编码归类、归类理由与品目条文引用、监管证件与目的国税率提示、归类争议处理与申报要素输出的全流程合规管理。 触发：归类商品海关编码、关务与贸易合规工作流、关务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509497392932"
  s2: "关务与贸易合规工作流"
  s3: "归类商品海关编码"
  experts: ["AGT-019", "AGT-044"]
  source: xpert-answer-pack
---
# 归类商品海关编码

> 二级工作流「关务与贸易合规工作流」· 三级任务「归类商品海关编码」· tid `7709037509497392932` · 隶属专家 AGT-019, AGT-044 · 状态 ready

## 技能说明

归类商品海关编码是「关务与贸易合规工作流」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖进出口商品HS编码归类、归类理由与品目条文引用、监管证件与目的国税率提示、归类争议处理与申报要素输出的全流程合规管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行12个SKU全量归类** — 对附件01全部12个SKU完成归类，6个套装均先做过套资格判定（5归并+1分报），无遗漏、无编造SKU，申报行数合计15行
2. **零售成套三条件判定正确** — 按SR-01三条件（多品目物品+同一需要/同一活动+成套零售包装）逐套核验：5套构成成套，GS-Care05因测温/清洁/修剪/擦拭多需要并列判定不构成成套
3. **GRI3(b)基本特征判定正确** — 4个归并套装主码正确：GS-Bath01→3401.30.00（制剂54.7%）、GS-Feed02→3924.10.00（喂养器具54.8%）、GS-Sleep03→9404.90.90（定型枕功能主导）、GS-Book04→9503.0…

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

- 本地安装：`cp -r xpert-skills/7709037509497392932 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509497392932/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
