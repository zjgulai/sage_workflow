---
name: xpert-7709037448731463467
description: "消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。 触发：记录数据合规证据、消费者与数据合规工作流、数据合规专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448731463467"
  s2: "消费者与数据合规工作流"
  s3: "记录数据合规证据"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 记录数据合规证据

> 二级工作流「消费者与数据合规工作流」· 三级任务「记录数据合规证据」· tid `7709037448731463467` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **提交证据全量核验** — 对附件03全部38件提交证据逐条核验并记录三态结论，分布=归档通过24/待补充8/退回6
2. **退回判定正确** — 识别6件退回并给出理由：EV-002旧版v3.1、EV-005草稿v0.9未签发、EV-009演练超12个月、EV-017日期倒置、EV-021 DPA届满、EV-027 PIA超12个月
3. **待补充判定正确** — 识别8件待补充并指出缺失要素：EV-004法务会签、EV-007二级类目明细、EV-012考核记录、EV-016撤回链路、EV-023单独同意样本、EV-032闭环证据2项、EV-035时间戳、EV-038 DSR附件2单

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

- 本地安装：`cp -r xpert-skills/7709037448731463467 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448731463467/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
