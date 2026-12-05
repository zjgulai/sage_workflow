---
name: xpert-7709037461356662569
description: " 触发：核验商品检验报告、商品质量标准工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461356662569"
  s2: "商品质量标准工作流"
  s3: "核验商品检验报告"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 核验商品检验报告

> 二级工作流「商品质量标准工作流」· 三级任务「核验商品检验报告」· tid `7709037461356662569` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01 REPT-01~10为准核验全部10份抽检报告与4家检测机构；确认核验基准日2026-03-06、采信四要件（CMA有效+范围匹配+要素齐全+批号在售+结论一致）
2. **报告要素完整性核验正确** — 按附件01 REPT-02的13项要素清单逐份核验：要素齐全8份；R-02缺授权签字人签字、R-08缺抽样见证人签字→要素不完整2份
3. **机构资质核验正确** — 4家机构按CMA/CNAS双证核验：JG-B CMA 2021C024-0566有效期至2026-02-28、基准日2026-03-06已过期6天→R-02/R-06资质过期判例（R-02系过期后签发2026-03-02）；JG-C授权范围…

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

- 本地安装：`cp -r xpert-skills/7709037461356662569 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461356662569/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
