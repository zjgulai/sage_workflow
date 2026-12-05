---
name: xpert-7709037547016212278
description: "客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。 触发：监控客户层级迁移、客户分层与画像工作流、客户分层运营经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037547016212278"
  s2: "客户分层与画像工作流"
  s3: "监控客户层级迁移"
  experts: ["AGT-034", "AGT-006"]
  source: xpert-answer-pack
---
# 监控客户层级迁移

> 二级工作流「客户分层与画像工作流」· 三级任务「监控客户层级迁移」· tid `7709037547016212278` · 隶属专家 AGT-034, AGT-006 · 状态 ready

## 技能说明

客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **双期层级判定完整执行** — 对110名客户按LT-002~010在两个快照日分别判定六层级：T1在册87人得钻石12/黄金22/白银18/新客7/普通1/沉睡27；T2在册110人得钻石17/黄金24/白银28/新客5/普通7/沉睡29
2. **窗口口径与边界处理正确** — 窗口=[snap-89d,snap]共90自然日：T1=2025-08-03~10-31、T2=2025-09-13~12-11；CU-102末单2025-08-03在T2窗口外判沉睡（白银→沉睡）、CU-103的2025-09-13订单恰…
3. **有效订单/退款与大促口径正确** — 窗口n90与gmv90仅计订单状态≠已退款订单的实付金额；CU-104唯一大促单（11-08实付460元）为已退款→T2窗口n90=0仍判沉睡，唤醒不成立；gmv90用实付金额（商品金额-券使用金额）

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

- 本地安装：`cp -r xpert-skills/7709037547016212278 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037547016212278/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
