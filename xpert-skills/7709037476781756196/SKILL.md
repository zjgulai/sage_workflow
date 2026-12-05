---
name: xpert-7709037476781756196
description: "客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill并交付“形成问题优先级与跨部门改进建议”。 触发：识别客户体验根因、客户体验洞察工作流、客服经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476781756196"
  s2: "客户体验洞察工作流"
  s3: "识别客户体验根因"
  experts: ["AGT-038"]
  source: xpert-answer-pack
---
# 识别客户体验根因

> 二级工作流「客户体验洞察工作流」· 三级任务「识别客户体验根因」· tid `7709037476781756196` · 隶属专家 AGT-038 · 状态 ready

## 技能说明

客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill并交付“形成问题优先级与跨部门改进建议”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三源VOC本域筛选全覆盖与准确性** — 对附件01/02/03三源分别执行附件05本域判定——差评按D1词典+D2子主题双命中、退货按一级原因∈{尺码偏差,描述与实物不符,图片与实物色差不符}、工单按问题类型∈本域5类，筛出本域差评705条/本域退货600单/本域工单405件，本…
2. **非本域排除与平台标签噪声处理** — 正确排除非本域VOC 3,690条（差评795/退货1,800/工单1,095），识别平台初筛标签约15%噪声并以附件05词典为准
3. **根因簇判定链执行（子主题×缺陷要素）** — 每条本域VOC按『子主题×SKU缺陷要素』判定链归入RC-1~RC-5，未命中缺陷要素或SKU未关联者入RC-9待核，不得仅凭评论文本罗列簇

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

- 本地安装：`cp -r xpert-skills/7709037476781756196 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476781756196/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
