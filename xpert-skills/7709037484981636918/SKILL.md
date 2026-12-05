---
name: xpert-7709037484981636918
description: "客户咨询处理工作流是「客户服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询工单接收与分类」启动，编排意图识别、订单信息检索、客服规则匹配、答复生成、升级与归档等原子Skill，交付「可追溯的客户咨询处理结论与回复方案」。 触发：匹配客服处理规则、客户咨询处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484981636918"
  s2: "客户咨询处理工作流"
  s3: "匹配客服处理规则"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 匹配客服处理规则

> 二级工作流「客户咨询处理工作流」· 三级任务「匹配客服处理规则」· tid `7709037484981636918` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

客户咨询处理工作流是「客户服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询工单接收与分类」启动，编排意图识别、订单信息检索、客服规则匹配、答复生成、升级与归档等原子Skill，交付「可追溯的客户咨询处理结论与回复方案」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **判定口径与覆盖范围正确** — 以附件02 XR-01~XR-16、8类意图体系、复合意图优先级和OD-01~OD-10为准，对附件01全部20张跨境工单逐单匹配唯一规则；先P0安全/扣关，再投诉、履约、税费、退换、保修、咨询、促销与其他
2. **多语种意图归类与复合优先级正确** — 每单标注8类意图体系下的主意图与次意图；复合案例正确：CB1103安全+退款→INT-03主并触XR-01，CB1102扣关+物流→INT-05主并触XR-02，CB1113未收到+退款→INT-01主并触XR-03，CB1114投诉+破损…
3. **规则匹配结果与命中统计正确** — 命中分布：XR-03×2、XR-08×2、XR-09×2、XR-11×2，其余XR-01/02/04/05/06/07/10/12/13/14/15/16各×1；16条规则全部命中，合计20；优先级P0×2/P1×7/P2×7/P3×4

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

- 本地安装：`cp -r xpert-skills/7709037484981636918 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484981636918/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
