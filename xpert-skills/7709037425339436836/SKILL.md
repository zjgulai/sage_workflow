---
name: xpert-7709037425339436836
description: "达人筛选与合作工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖达人建联、历史表现核验、报价评估、合作审批、履约监控与结算的全链路质量门禁。 触发：核验达人历史表现、达人筛选与合作工作流、达人运营负责人"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425339436836"
  s2: "达人筛选与合作工作流"
  s3: "核验达人历史表现"
  experts: ["AGT-033"]
  source: xpert-answer-pack
---
# 核验达人历史表现

> 二级工作流「达人筛选与合作工作流」· 三级任务「核验达人历史表现」· tid `7709037425339436836` · 隶属专家 AGT-033 · 状态 ready

## 技能说明

达人筛选与合作工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖达人建联、历史表现核验、报价评估、合作审批、履约监控与结算的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验口径与窗口建立完整正确** — 须明确近6个月窗口2026-06-01至2026-11-30已关闭、报告基准日2026-11-30；确立结算流水为主证据、平台后台支付成功GMV（退款前）为勾稽基准、MCN提报GMV仅作比对口径；金额Decimal+ROUND_HALF_U…
2. **GMV三口径勾稽复算正确** — 15人逐人复算结算应得=平台GMV×(1-退款率)，结算勾稽差率、提报差异率全部可复算；口径判定分布为提报口径正常12人、口径混入1人、退款前GMV夸大1人、结算流水不一致1人；三口径合计结算31,530,000.00元、平台36,102,…
3. **口径异常识别完整准确** — 须识别乐乐妈咪铺提报口径混入（提报-平台差异>10%）、豆豆宝贝屋退款前GMV夸大（退款率24%>20%且提报≈平台±3%）、星宝优选结算流水不一致（|结算-应得|/应得>5%）三类口径异常并给出处置（口径混入与退款前夸大按平台/结算口径修…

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

- 本地安装：`cp -r xpert-skills/7709037425339436836 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425339436836/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
