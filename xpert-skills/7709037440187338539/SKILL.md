---
name: xpert-7709037440187338539
description: " 触发：评估供应商服务表现、供应商绩效与退出工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037440187338539"
  s2: "供应商绩效与退出工作流"
  s3: "评估供应商服务表现"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 评估供应商服务表现

> 二级工作流「供应商绩效与退出工作流」· 三级任务「评估供应商服务表现」· tid `7709037440187338539` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围与事件台账完整性** — 正确识别本评估期2026-10-01至2026-12-31共92天、12家核心供应商、5个品类、16个供应商×品类评分格、10个计分服务维度与CMP投诉口径；服务事件台账共413条（计分服务事件385条+投诉协同问题28条），逐条使用事件编…
2. **服务维度口径与达成判定执行** — 正确执行10个计分服务维度的达成判定口径：le类（D01/D02/D04/D05/D06/D07）实际值≤SLA判达成，doc类（D03）补充次数=0判达成，diff类（D08/D10）天数差≥0判达成（0=恰好截止日），ge类（D09）距…
3. **供应商×品类服务得分测算与评级判定** — 按16个评分格分别汇总各维度达成率，格得分=Σ(维度权重×维度达成率)×100保留2位小数；≥85优秀、≥70良好、≥55合格、<55需辅导（恰压线含边界判高档）；SV-05×洗护得分恰=70.00判良好；格评级分布为优秀5格、良好3格、合…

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

- 本地安装：`cp -r xpert-skills/7709037440187338539 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037440187338539/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
