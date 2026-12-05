---
name: xpert-7709037442858307391
description: " 触发：识别目标市场监管要求、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442858307391"
  s2: "目标市场进入工作流"
  s3: "识别目标市场监管要求"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 识别目标市场监管要求

> 二级工作流「目标市场进入工作流」· 三级任务「识别目标市场监管要求」· tid `7709037442858307391` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 RR-01~08为准：识别基准日2026-03-02、全集=附件01出海SKU-01~SKU-12共12项（纸尿裤4+洗护4+喂养4）、要求目录=附件03共16项（SFDA/SASO/GSO三主体）；识别输出=适用要求矩阵+缺口…
2. **监管管辖通道判定正确** — 按RR-01按产品实质属性判通道：SFDA通道5项（化妆品SKU-05~08+食品SKU-12）；SASO SABER通道6项（吸收性卫生用品SKU-01~04+食品接触器具SKU-09+含电低压电器SKU-11）；GSO G-Mark通道…
3. **类目基线映射正确** — 按RR-02：纸尿裤4项各命中RQ-07/08/13/14/15=5项；洗护4项各命中RQ-01/02/13/14/15=5项；SKU-09食品接触命中RQ-05/07/08/13/14/15=6项；SKU-11含电命中RQ-07/08/0…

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

- 本地安装：`cp -r xpert-skills/7709037442858307391 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442858307391/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
