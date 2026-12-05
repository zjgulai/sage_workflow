---
name: xpert-7709037509586095914
description: " 触发：评估组织方案影响、组织与零售人力规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509586095914"
  s2: "组织与零售人力规划工作流"
  s3: "评估组织方案影响"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 评估组织方案影响

> 二级工作流「组织与零售人力规划工作流」· 三级任务「评估组织方案影响」· tid `7709037509586095914` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **人员安置四分法与编制总量正确** — 68名在册员工互斥划分为原岗留任24人（35.3%）、内部转岗18人（26.5%）、O2O共享池整合12人（17.6%）、合规优化分流14人（20.6%），保留编制合计54人，加总严格等于68人
2. **管理层级与Span of Control合规重算准确** — 准确算得管理层级由5级降至3级，管理岗由17人降至6人（占比25.0%→11.1%），平均Span由3.94升至8.83；As-Is合规率8/17(47.1%)、To-Be合规率5/6(83.3%)，准确识别E10（SH-S01店长Span…
3. **N+1法务遣散与边界案例复算准确** — 14名合规优化分流人员N+1遣散费合计420,447.00元；准确应用司龄分段折算（余<6月0.5、余≥6月1.0）及城市3倍社平封顶规则，精准识别E02上海3倍封顶截断（143,647.00元）与E36不足半年按0.5N（9,500.00…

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

- 本地安装：`cp -r xpert-skills/7709037509586095914 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509586095914/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
