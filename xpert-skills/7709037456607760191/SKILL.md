---
name: xpert-7709037456607760191
description: "商家分层经营工作流是「商家运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"双11大促启动前商家池健康诊断\"启动，编排原子Skill并交付\"形成可复算、可分层、可执行的商家增长瓶颈诊断报告\"。 触发：诊断商家增长瓶颈、商家分层经营工作流、商家运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456607760191"
  s2: "商家分层经营工作流"
  s3: "诊断商家增长瓶颈"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 诊断商家增长瓶颈

> 二级工作流「商家分层经营工作流」· 三级任务「诊断商家增长瓶颈」· tid `7709037456607760191` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家分层经营工作流是「商家运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"双11大促启动前商家池健康诊断"启动，编排原子Skill并交付"形成可复算、可分层、可执行的商家增长瓶颈诊断报告"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **MID-02 多账期指标复算与加权汇总正确** — 由附件01三账期与附件02聚合复算22家全部经营指标，全池90天GMV ¥49,590,000.00、净GMV ¥46,615,720.00、加权同比+4.77%、复购率29.07%、UPT 1.88、付费ROI 2.31、品退率1.95%…
2. **MID-03 隐性衰老识别准确且强制降档** — 准确识别3家隐性衰老商家（MB-211绵绵柔护、MB-212贝适吸喂、MB-213洁诺童肌）：表面GMV同比在-5%~+8%平稳区间（+2.41%/+1.19%/-1.81%），但老客GMV同比<=-10%(-16.48%/-19.21%/…
3. **MID-04 腰部四层分层逻辑与人数分布正确** — 严格按MID-04互斥优先级划定：M1 4家(MB-201~204)、M2 6家(MB-205~210)、M3 8家(MB-211~218)、M4 4家(MB-219~222)；合规红线(MB-219/220/221)及纯经营恶化(MB-2…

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

- 本地安装：`cp -r xpert-skills/7709037456607760191 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456607760191/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
