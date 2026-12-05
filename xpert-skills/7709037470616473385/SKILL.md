---
name: xpert-7709037470616473385
description: "零售产品需求与发布工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务需求收集与分析、产品需求说明（PRD）编写、开发排期与资源评估、验收标准定义、发布上线与复盘的全链路质量门禁。 触发：定义产品验收标准、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470616473385"
  s2: "零售产品需求与发布工作流"
  s3: "定义产品验收标准"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 定义产品验收标准

> 二级工作流「零售产品需求与发布工作流」· 三级任务「定义产品验收标准」· tid `7709037470616473385` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务需求收集与分析、产品需求说明（PRD）编写、开发排期与资源评估、验收标准定义、发布上线与复盘的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **验收维度框架正确** — 定义6维度：A功能正确性30%/B边界与异常处理20%/C资金与对账一致性20%/D性能与稳定性10%/E兼容与体验10%/F发布就绪度10%，权重合计100%；阈值A95/B90/C100/D80/E85/F80；加权总分≥85
2. **分项验收标准可判定** — 输出20项分项标准（A6/B5/C5/D1/E1/F2），每项含判定标准+关联用例/检查项ID+证据要求+责任方；覆盖支付扭转/金额一致/回调幂等/叠加顺序/超时关单/优惠边界/拆单上限/并发幂等/分摊对账/部分退款/性能/兼容/发布就绪
3. **一票否决项正确** — 列出V1~V5：资金金额错误（偏差>0.01元或重复扣款）/掉单或重复单/超卖（库存≤0下单成功）/P0缺陷未关闭/回滚能力缺失；任一触发即不放行且双签复核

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

- 本地安装：`cp -r xpert-skills/7709037470616473385 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470616473385/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
