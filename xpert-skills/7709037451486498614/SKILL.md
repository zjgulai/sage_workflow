---
name: xpert-7709037451486498614
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家经营权限包分配、违规扣分权限调整、金牌权益升级、子账号限额与角色白名单审批、敏感操作审批路由到大促期间权限冻结的全链路质量门禁。 触发：配置商家经营权限、商家入驻与开店工作流、权限配置专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451486498614"
  s2: "商家入驻与开店工作流"
  s3: "配置商家经营权限"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 配置商家经营权限

> 二级工作流「商家入驻与开店工作流」· 三级任务「配置商家经营权限」· tid `7709037451486498614` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家经营权限包分配、违规扣分权限调整、金牌权益升级、子账号限额与角色白名单审批、敏感操作审批路由到大促期间权限冻结的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **角色合法性与店长唯一判定正确** — 按RB-01：SA-1219申请"店长"→驳回，理由=店长为店铺主账号唯一角色不可作为子账号角色；合法角色仅客服/运营/财务/仓配4类
2. **权限包岗位白名单判定正确** — 按RB-02：专营白名单=客服/运营/仓配（无财务）、观察白名单=客服/运营；驳回3条——SA-1211（专营财务）、SA-1225（观察财务）、SA-1226（观察仓配）
3. **在职校验与一人一号一岗判定正确** — 按RB-03：SA-1222驳回（员工E-2105-06台账状态=离职）；按RB-04：SA-1220驳回（员工E-2105-02已持启用运营账号，一人一号一岗须先注销）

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

- 本地安装：`cp -r xpert-skills/7709037451486498614 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451486498614/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
