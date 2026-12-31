---
name: xpert-7709037418725035817
description: "客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。 触发：识别客户咨询意图、客户咨询处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037418725035817"
  s2: "客户咨询处理工作流"
  s3: "识别客户咨询意图"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 识别客户咨询意图

> 二级工作流「客户咨询处理工作流」· 三级任务「识别客户咨询意图」· tid `7709037418725035817` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **任务性质与验收口径锁定正确** — 明确本题是智能客服训练语料已标注样本的质量验收+难例仲裁，不是裸标注新咨询；锁定基准日2025-11-20 12:00、样本窗口2025-11-12~11-19、状态vocabulary、统计分母、次意图集合比较和百分比6位小数
2. **8类体系与纠正后分布正确** — 完整使用I01~I08且纠正后分布为I05=8、I04=12、I07=6、I03=10、I02=7、I01=8、I06=7、I08=10，合计68并8类全覆盖；复合意图15条，占22.058824%
3. **原标注比对与准确率正确** — 状态计数必须为通过-常规27、通过-仲裁11、纠正-主意图16、纠正-次意图14；精确通过38/68=55.882353%，主意图一致52/68=76.470588%，纠正样本30条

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

- 本地安装：`cp -r xpert-skills/7709037418725035817 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037418725035817/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
