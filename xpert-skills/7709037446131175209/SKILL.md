---
name: xpert-7709037446131175209
description: " 触发：核验商品原产地信息、关务与贸易合规工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446131175209"
  s2: "关务与贸易合规工作流"
  s3: "核验商品原产地信息"
  experts: ["AGT-019", "AGT-044"]
  source: xpert-answer-pack
---
# 核验商品原产地信息

> 二级工作流「关务与贸易合规工作流」· 三级任务「核验商品原产地信息」· tid `7709037446131175209` · 隶属专家 AGT-019, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01 ORIG-01~10为准核验全部12个SKU与8份证明文件；确认越南/泰国/马来西亚均为RCEP缔约方、累积范围=中国+14缔约方
2. **VNM归集与累积规则正确** — 逐材料区分RCEP缔约方与非缔约方：OG-03日本避震组件210、OG-06越南坯布14、OG-07泰国乳胶180+马来椰棕60按累积计入原产不计VNM；德国电机145/PPSU粒20、美国轴承60/TPE粒16、印度棉纱8/坯布138/棉…
3. **RVC逐值计算正确** — RVC=（出厂价-VNM）/出厂价：OG-03=95.3%、OG-04=54.7%、OG-05=55.6%、OG-06=77.8%、OG-08=42.9%、OG-09=34.3%、OG-12=54.2%；阈值口径≥40%含等号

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

- 本地安装：`cp -r xpert-skills/7709037446131175209 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446131175209/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
