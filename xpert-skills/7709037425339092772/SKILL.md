---
name: xpert-7709037425339092772
description: "关务与贸易合规工作流是「合规与关务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"商品HS编码需复核或海关归类质疑触发\"启动，编排原子Skill并交付\"形成可审计的HS编码归类复核与预裁定结论\"。 触发：归类商品海关编码、关务与贸易合规工作流、关务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425339092772"
  s2: "关务与贸易合规工作流"
  s3: "归类商品海关编码"
  experts: ["AGT-019", "AGT-044"]
  source: xpert-answer-pack
---
# 归类商品海关编码

> 二级工作流「关务与贸易合规工作流」· 三级任务「归类商品海关编码」· tid `7709037425339092772` · 隶属专家 AGT-019, AGT-044 · 状态 ready

## 技能说明

关务与贸易合规工作流是「合规与关务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"商品HS编码需复核或海关归类质疑触发"启动，编排原子Skill并交付"形成可审计的HS编码归类复核与预裁定结论"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件04 RV-01~08为准：对20个在架SKU逐一判定五态——维持7/税则改版更新5/更正5/预裁定2/补充资料1；基准日2025-12-15，2026版税则2026-01-01生效，年货节申报2025-12-20起切换；明确区分改版…
2. **维持SKU判定正确** — 7个维持SKU编码与依据正确：NB-02 9619.00、BF-240 3924.10、BS-6P 6302.21、ST-1000 8715.00、TK-200 9503.00、MT-04 6111.20、NP-05 3926.90，均有G…
3. **税则改版更新判定正确** — 5个改版SKU新编码与对照表一致：FW-80 3401.19→3401.30、LC-02 3304.99→3304.91、WS-01 3304.99→3304.92、SB-03 8516.79→8516.72、BM-02 8525.89→8…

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

- 本地安装：`cp -r xpert-skills/7709037425339092772 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425339092772/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
