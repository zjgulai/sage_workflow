---
name: xpert-7709037509586489130
description: " 触发：计算门店岗位需求、门店排班与工时工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509586489130"
  s2: "门店排班与工时工作流"
  s3: "计算门店岗位需求"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 计算门店岗位需求

> 二级工作流「门店排班与工时工作流」· 三级任务「计算门店岗位需求」· tid `7709037509586489130` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **门店范围、周期与币种边界正确** — 严格限定国内2直营旗舰店（SH-S01上海静安、CD-S01成都太古里）、双12大促周2025-12-08~12-14（7天×12h=168小时槽、42班次槽）、全表CNY口径，不编制具体员工姓名排班，不混入北美合作店或USD口径
2. **四岗位分时标准工时（净作业工时）复算准确** — 按DEM-02~05联立附件01~03准确计算168小时槽四岗标准作业工时：两店周净作业工时合计639.19h（SH-S01 352.55h、CD-S01 286.64h），分岗为育儿顾问179.95h、收银结算127.60h、理货补货18…
3. **安全负荷率与最低在岗折算正确** — 正确应用排队/时效SLA对应的安全负荷上限（育儿顾问85%、收银75%、理货90%、O2O 80%）向上取整，且营业小时每店每岗最低1人保底：max(1, ceil(标准工时/安全负荷上限))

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

- 本地安装：`cp -r xpert-skills/7709037509586489130 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509586489130/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
