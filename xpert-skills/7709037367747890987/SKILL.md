---
name: xpert-7709037367747890987
description: " 触发：提交市场进入审批、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037367747890987"
  s2: "目标市场进入工作流"
  s3: "提交市场进入审批"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 提交市场进入审批

> 二级工作流「目标市场进入工作流」· 三级任务「提交市场进入审批」· tid `7709037367747890987` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01 AR-01~08为准：审批三件套=合规预算+渠道保证金+首年ROI测算合并上会（AP-2026-001，上会日2026-02-12）；市场范围=GCC首阶段3国（沙特/阿联酋/科威特）×3类目（纸尿裤/洗护/喂养）；金额单位一律…
2. **合规预算归集正确** — 附件02 CM-01~CM-13按费用性质分列：一次性投入10项合计57.9万（SABER PCoC8.5/SFDA洗护7.6/SFDA喂养6.8/ECAS5.4/Montaji4.9/食品接触3.8/KUCAS PAI3.6/KUCAS …
3. **准入覆盖核查正确** — 3国×3类目=9格准入路径全覆盖：沙特=SABER/SFDA eCosma+清真/SFDA食品接触+清真；阿联酋=ECAS/Montaji+清真/食品接触注册+清真；科威特=KUCAS PAI/KUCAS TIR+清真/喂养用品按阿联酋注册…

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

- 本地安装：`cp -r xpert-skills/7709037367747890987 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037367747890987/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
