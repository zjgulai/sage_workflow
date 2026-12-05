---
name: xpert-7709037500568227627
description: " 触发：生成隐私影响评估、消费者与数据合规工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500568227627"
  s2: "消费者与数据合规工作流"
  s3: "生成隐私影响评估"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 生成隐私影响评估

> 二级工作流「消费者与数据合规工作流」· 三级任务「生成隐私影响评估」· tid `7709037500568227627` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件03 PIA-01~08为准：处理顺序=范围确认→风险登记核对→固有评分→缓解映射与残余→三门禁判定→整改项；评估基准日2026-01-05、计划上线日2026-01-20；评估对象=附件01 PA-01~12全部12项活动与附件03…
2. **固有评分与等级正确** — 分=L×I，等级低≤5/中6~11/高12~19/极高≥20：R-01=20极高；R-02/R-03/R-05/R-07/R-08=12高；R-06=16高；R-04/R-09=8中；R-10=10中。固有分布=极高1/高6/中3/低0
3. **未成年人特别规则适用正确** — 涉未成年人风险项9项（仅R-03成人向）；PIA-05校准=涉未项I≥4且涉生物识别未单独同意项I=5：R-01（面部特征+未单独同意）I=5、R-10（未成年人画像）I=5、其余涉未项I≥4；登记册已按此校准，评估须显式引用该规则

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

- 本地安装：`cp -r xpert-skills/7709037500568227627 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500568227627/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
