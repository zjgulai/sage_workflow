---
name: xpert-7709037366141587236
description: "客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。 触发：生成客户答复建议、客户咨询处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037366141587236"
  s2: "客户咨询处理工作流"
  s3: "生成客户答复建议"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 生成客户答复建议

> 二级工作流「客户咨询处理工作流」· 三级任务「生成客户答复建议」· tid `7709037366141587236` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **8类意图体系与复合优先级判定** — 84条工单均给出主意图；分布必须为尺码27、敏感肌23、材质19、使用4、价格4、库存3、售后2、人工2；复合意图21条且次意图全部标注；执行I8>I3>I2>I1>I4>I7>I5>I6与退换政策例外
2. **尺码判定与数据质量控制** — 56条进入尺码判定、28条无需尺码判断；51条可推荐尺码分布NB1/S4/M14/L11/XL12/XXL5/XXXL4；缺体重2、数据冲突1、超出覆盖2；重叠区33条、端点3条；偏紧取大、偏松取小、冲突结论不同不唯一推荐
3. **材质成分与系列建议专业准确** — 分层面层/芯体/底膜说明4个系列；准确表述云朵柔、蚕丝感、轻氧薄、夜安裤差异；SAP不作为直接贴肤面层；系列建议分布云朵柔35、蚕丝感31、轻氧薄8、夜安裤10；系列对比和竞品比较客观可核验；2条XXXL系列覆盖纠偏正确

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

- 本地安装：`cp -r xpert-skills/7709037366141587236 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037366141587236/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
