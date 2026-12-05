---
name: xpert-7709037461356252969
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家类目资质材料核验、必需资质齐全性检查、证照有效期判定、经营范围匹配、品牌授权核验、保证金前置到四级结论出具的全链路质量门禁。 触发：核验商家类目资质、商家入驻与开店工作流、资质审核专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461356252969"
  s2: "商家入驻与开店工作流"
  s3: "核验商家类目资质"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 核验商家类目资质

> 二级工作流「商家入驻与开店工作流」· 三级任务「核验商家类目资质」· tid `7709037461356252969` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家类目资质材料核验、必需资质齐全性检查、证照有效期判定、经营范围匹配、品牌授权核验、保证金前置到四级结论出具的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **差异化必需清单核对正确** — 按TS-01对25条商家×类目结论逐项核对差异化必需资质：F1需营业执照+食品经营许可证+SC生产许可证+食品类目备案；F2按声明子类目区分（普通化妆品→备案凭证/儿童防晒等特殊化妆品→注册证）；F3按声明子类目区分CCC目录内必需/目录外…
2. **证照有效期三档判定正确** — 按TS-02：≥180天有效/90~179天临期/<90天（含已过期）无效；无效2条（M-2305许可证剩45天、M-2318 CCC过期62天）、临期3条（M-2306 SC剩135天、M-2313备案凭证剩130天、M-2319 CCC…
3. **许可证载明事项匹配正确** — 按TS-03：M-2304食品经营许可证经营项目不含婴幼儿配方乳粉；M-2311儿童防晒属特殊化妆品须注册证、备案凭证不替代；M-2321 CCC认证范围=塑胶玩具不覆盖电动玩具且营业执照「日用百货零售」不含玩具/母婴（双原因）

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

- 本地安装：`cp -r xpert-skills/7709037461356252969 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461356252969/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
