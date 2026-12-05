---
name: xpert-7709037509585915690
description: " 触发：优化客户触达频次、客户生命周期运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509585915690"
  s2: "客户生命周期运营工作流"
  s3: "优化客户触达频次"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 优化客户触达频次

> 二级工作流「客户生命周期运营工作流」· 三级任务「优化客户触达频次」· tid `7709037509585915690` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件03 FR-01~08为准：基线4次/7天、阶段上限P1=5/P2=6/P3=4(不放宽)/P4=6、每阶段=1个7天窗口；会员池48,000、可触达32,279（S1 5,084/S2 2,520/S3 6,270/S4 7,840…
2. **疲劳度评分正确** — 子分折算：退订倾向=退订率%×80（24.0/36.0/28.0/48.0/60.0/32.0/96.0）、打开衰减=降幅pp×2（10/24/16/50/60/20/90）、投诉倾向=投诉率%×400（8/16/12/32/40/20/7…
3. **疲劳分层与频控矩阵正确** — 低档S1/S2/S3/S5按5/6/4/6；中档S4/S4B放宽阶段−1且非放宽维持4→4/5/4/5；高档S6全档抑制至3；矩阵须区分非白名单生效上限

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

- 本地安装：`cp -r xpert-skills/7709037509585915690 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509585915690/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
