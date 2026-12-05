---
name: xpert-7709037347878915903
description: "客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。 触发：提炼客户问题意图、客服知识与话术工作流、客服知识运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037347878915903"
  s2: "客服知识与话术工作流"
  s3: "提炼客户问题意图"
  experts: ["AGT-036", "AGT-039"]
  source: xpert-answer-pack
---
# 提炼客户问题意图

> 二级工作流「客服知识与话术工作流」· 三级任务「提炼客户问题意图」· tid `7709037347878915903` · 隶属专家 AGT-036, AGT-039 · 状态 ready

## 技能说明

客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **清洗规则执行完整且首要原因互斥** — 清洗前72张必须拆成有效60张、无效12张；六类首要原因为重复工单2张、测试/演练2张、短文本无信息2张、营销/机器人2张、证据缺失2张、越界非售后2张；任一工单不得重复计入多个原因
2. **重复、短文本、营销和证据边界判定正确** — 1440分钟重复无效1例、1441分钟有效1例；10字有效1例；0.89营销分有效1例；第二轮补齐不得误判
3. **最终意图聚类完整且互斥闭合** — 有效60张全部进入11个最终簇；分布为尺码选择与穿戴适配共8张、产品质量与破损瑕疵共6张、物流配送时效与包装破损共6张、退换货与退款进度共7张、价格优惠与活动规则共5张、使用方法与操作指导共6张、成分安全与适用年龄共5张、发票订单与账户服务…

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

- 本地安装：`cp -r xpert-skills/7709037347878915903 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037347878915903/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
