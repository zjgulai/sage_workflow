---
name: xpert-7709037541705813779
description: "供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。 触发：比较供应商报价条件、供应商寻源工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541705813779"
  s2: "供应商寻源工作流"
  s3: "比较供应商报价条件"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 比较供应商报价条件

> 二级工作流「供应商寻源工作流」· 三级任务「比较供应商报价条件」· tid `7709037541705813779` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01为准：物料=婴幼儿配方奶粉用脱脂乳粉、年用量1,000吨、采购计划=首批400吨（2026-02到仓）+后续3批各200吨、目标成本TCO-ANN≤¥25,800/吨、基准日2025-11-01；对4家供应商完整评估
2. **门槛判定正确** — G1~G6判定：SUP-US4加州乳品落选（首个未过门槛G5境外生产企业注册证书2026-01-31<2026-03-31未覆盖首批到货窗口）；SUP-NZ1/SUP-AU2/SUP-EU3全部通过（G1 AU2/US4恰=门槛日、G4 U…
3. **三术语统一换算公式正确** — FOB→货款+国际运费+保险=CIF等效→关税（完税价格×10%）→增值税（（完税价格+关税）×13%）；CIF→CIF价即完税价格→关税→增值税；DDP→EUR分项合计×汇率即到港完税货值（关税增值税内含）；到岸总成本=到港完税货值+付款…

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

- 本地安装：`cp -r xpert-skills/7709037541705813779 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541705813779/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
