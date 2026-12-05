---
name: xpert-7709037442858962751
description: "消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。 触发：识别个人信息处理活动、消费者与数据合规工作流、个人信息保护专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442858962751"
  s2: "消费者与数据合规工作流"
  s3: "识别个人信息处理活动"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 识别个人信息处理活动

> 二级工作流「消费者与数据合规工作流」· 三级任务「识别个人信息处理活动」· tid `7709037442858962751` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **处理活动识别粒度与总量正确** — 按前端功能模块×处理目的展开并登记35条处理活动（ROPA-001~035编号连续），总数=申报目的36条-剔除2条+补充1条
2. **剔除规则执行正确** — 识别FE-07崩溃与性能统计（友盟聚合指标）与MP-02直播间热度统计（聚合计数）不涉及可识别自然人，按FE-DP-008剔除且不登记
3. **补充登记判定正确** — 通过字段字典'关联处理目的'比对发现MP-01步数兑换积分未申报，按FE-DP-009补充登记并注明字段佐证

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

- 本地安装：`cp -r xpert-skills/7709037442858962751 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442858962751/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
