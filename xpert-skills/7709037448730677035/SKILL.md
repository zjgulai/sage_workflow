---
name: xpert-7709037448730677035
description: "客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill并交付“形成问题优先级与跨部门改进建议”。 触发：识别客户体验根因、客户体验洞察工作流、客服经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448730677035"
  s2: "客户体验洞察工作流"
  s3: "识别客户体验根因"
  experts: ["AGT-038"]
  source: xpert-answer-pack
---
# 识别客户体验根因

> 二级工作流「客户体验洞察工作流」· 三级任务「识别客户体验根因」· tid `7709037448730677035` · 隶属专家 AGT-038 · 状态 ready

## 技能说明

客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill并交付“形成问题优先级与跨部门改进建议”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **分析窗口、指标口径与连续下滑判定准确性** — 按AR-01/AR-02锁定复盘期=2026Q1（2026-01~03）vs基线=2025Q4（2025-10~12）；季度值按当季月度样本池化（非月度均值再平均）；NPS=（推荐者9-10分-贬损者0-6分）/当期有效调研样本、CSAT=…
2. **五域负面声量三源归集口径（AR-03）** — 2026Q1五域负面声量=工单+差评（星级≤3且问题域=d）+退货/履约异常（关联问题域=d）三源等权计数；「其他」域不计入分解分母；Q1合计896件=物流时效267+尺码描述198+客服响应186+价格感知135+履约破损110；声量占比…
3. **域恶化幅度与贡献度分解公式复算（AR-04/05）** — 恶化幅度m_d=域得分Q4池化均值-Q1池化均值（正值=恶化，保留3位小数）：物流0.599/尺码0.532/客服0.417/价格0.422/破损0.326；贡献度C_d=（声量占比_d×恶化幅度_d）/Σraw×100%=36.71%/2…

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

- 本地安装：`cp -r xpert-skills/7709037448730677035 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448730677035/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
