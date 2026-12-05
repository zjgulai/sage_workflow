---
name: xpert-7709037509498179364
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家经营权限包分配、违规扣分权限调整、金牌权益升级、子账号限额与角色白名单审批、敏感操作审批路由到大促期间权限冻结的全链路质量门禁。 触发：配置商家经营权限、商家入驻与开店工作流、权限配置专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509498179364"
  s2: "商家入驻与开店工作流"
  s3: "配置商家经营权限"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 配置商家经营权限

> 二级工作流「商家入驻与开店工作流」· 三级任务「配置商家经营权限」· tid `7709037509498179364` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家经营权限包分配、违规扣分权限调整、金牌权益升级、子账号限额与角色白名单审批、敏感操作审批路由到大促期间权限冻结的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **观察包资格判定（TP-01）正确** — 开店<60天观察包商家申请全部驳回：TR-11 M-1417（32天）、TR-24 M-1418（47天），并说明观察包不开放临时授权
2. **风控门槛判定（TP-02）正确** — 扣分≥6全驳3条（TR-07扣7/TR-12扣8/TR-23扣6恰达线）；3≤扣分<6可批但不可批T2：TR-06 M-1404扣4仅驳T2，同商T1/T4照批
3. **权限包×权限项矩阵判定（TP-03）正确** — 专营不可申请T2改价（TR-15 M-1408驳回）、旗舰不可申请T5退款下放（TR-27 M-1405驳回）；矩阵内申请不误驳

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

- 本地安装：`cp -r xpert-skills/7709037509498179364 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509498179364/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
