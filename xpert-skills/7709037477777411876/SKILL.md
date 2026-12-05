---
name: xpert-7709037477777411876
description: "拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。 触发：配置新客触达规则、拉新与激活工作流、CRM运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477777411876"
  s2: "拉新与激活工作流"
  s3: "配置新客触达规则"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 配置新客触达规则

> 二级工作流「拉新与激活工作流」· 三级任务「配置新客触达规则」· tid `7709037477777411876` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **分群覆盖与序列组装正确** — 为G1/G2/G3/G4四分群各配置T+0/1/3/7序列共16条规则
2. **备选与非新客域步骤处置正确** — R-17经顺延疲劳度/频控均可满足但因CP-04每序列限1张券不纳入；R-18合规但边际增量低列入下期A/B测试；D-01/D-02非新客域不纳入
3. **疲劳度模型与频控双约束校验正确** — 按E-11递推F_d=0.7×F_{d-1}+当日值、阈值2.0、顺延≤3天；识别G1 R-03(T+3 SMS券)触达后2.20超限顺延至T+4（落地1.99），其余15步一次通过；各组峰值1.99/1.42/1.86/1.50；各组任意…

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

- 本地安装：`cp -r xpert-skills/7709037477777411876 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477777411876/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
