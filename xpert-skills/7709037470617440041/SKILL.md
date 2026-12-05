---
name: xpert-7709037470617440041
description: "客户生命周期运营工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、旅程设计、触达编排与效果测算的全链路质量门禁。 触发：设计客户触达旅程、客户生命周期运营工作流、会员运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470617440041"
  s2: "客户生命周期运营工作流"
  s3: "设计客户触达旅程"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 设计客户触达旅程

> 二级工作流「客户生命周期运营工作流」· 三级任务「设计客户触达旅程」· tid `7709037470617440041` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户生命周期运营工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户分层、旅程设计、触达编排与效果测算的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **人群划分与覆盖正确** — 4,000人首购队列按首单品类分为4个互斥分群：N1纸尿裤/消耗品1,300、N2奶粉/辅食900、N3洗护/服饰/寝居1,100、N4大件/耐用品700，合计=4,000；口径为2025-10首购成交客户
2. **四阶段旅程结构完整** — 旅程按欢迎期(D0-7)/二单转化期(D8-30)/入群私域期(D31-60)/忠诚培育期(D61-90)四阶段编排共14步；每步含触发时点/渠道/动作内容/券或权益/覆盖口径要素
3. **分支规则落实正确** — BR-01未二单者执行B3/B4（覆盖=可触达−预期二单=1,982）；BR-02未入群者执行C2（1,625）、已入群执行C3/C4（1,197）；BR-03高潜=可触达×二单率×入群率=364人双触达、标准组2,458人单邮件；BR-0…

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

- 本地安装：`cp -r xpert-skills/7709037470617440041 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470617440041/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
