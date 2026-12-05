---
name: xpert-7709037520256044836
description: "拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。 触发：配置新客触达规则、拉新与激活工作流、CRM运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520256044836"
  s2: "拉新与激活工作流"
  s3: "配置新客触达规则"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 配置新客触达规则

> 二级工作流「拉新与激活工作流」· 三级任务「配置新客触达规则」· tid `7709037520256044836` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **分层覆盖与序列组装正确** — 按沉睡天数×首单消费力分4层（S1 90~180天且首单≥$100/S2 90~180天且首单<$100/S3 181~365天/S4 366~1095天），各配5步序列共20条规则
2. **备选与非本域步骤处置正确** — W-21因与固定时点步骤叠加致同周3次>2上限不纳入；W-22因券面额$15>客单×15%上限$11.40违反CP-01不纳入；D-01/D-02非本域不纳入
3. **频控合规校验正确** — 各序列单周最大触达S1=2、S2=2、S3=2、S4=1，均≤2次/7天；识别W-21叠加冲突场景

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

- 本地安装：`cp -r xpert-skills/7709037520256044836 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520256044836/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
