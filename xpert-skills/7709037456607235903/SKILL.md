---
name: xpert-7709037456607235903
description: " 触发：识别目标市场监管要求、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456607235903"
  s2: "目标市场进入工作流"
  s3: "识别目标市场监管要求"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 识别目标市场监管要求

> 二级工作流「目标市场进入工作流」· 三级任务「识别目标市场监管要求」· tid `7709037456607235903` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 RR-01~08为准：全集=附件01首批拟售SKU-U01~SKU-U15共15项；双层结构=联邦FR-01~FR-14（附件03）+州级加层ST-01~ST-05（附件04）；输出=要求项矩阵（SKU×命中规则=1行）；判定顺…
2. **联邦适用判定正确** — 按RR-02类目映射复算：纸尿裤→FR-01/03/13；护肤·洗护→FR-05/13；喂养·餐具→FR-01/03/07/13；纺织四目→FR-01/03/10/11/13；玩具→FR-01/02/03/13；辅食→FR-08/13；婴配…
3. **州级加层判定正确** — 按RR-04复算：ST-01加州Prop65评估义务→全部15项SKU；ST-02纺织品PFAS禁令（CA AB-1817等）→纺织品类目4项（SKU-U06/07/08/13，无纺布纸尿裤不列）；ST-03华盛顿CHCC→儿童产品标记=是…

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

- 本地安装：`cp -r xpert-skills/7709037456607235903 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456607235903/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
