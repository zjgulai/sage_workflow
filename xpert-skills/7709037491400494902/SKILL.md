---
name: xpert-7709037491400494902
description: "采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。 触发：核验采购合同条款、采购谈判与合同工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491400494902"
  s2: "采购谈判与合同工作流"
  s3: "核验采购合同条款"
  experts: ["AGT-015", "AGT-043"]
  source: xpert-answer-pack
---
# 核验采购合同条款

> 二级工作流「采购谈判与合同工作流」· 三级任务「核验采购合同条款」· tid `7709037491400494902` · 隶属专家 AGT-015, AGT-043 · 状态 ready

## 技能说明

采购谈判与合同工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「采购需求确认与供应商报价收集」启动，编排商务条款比较、谈判、合同拟定、审批提交与履约跟踪等原子Skill，交付「可审计的商务条款比较结论与采购合同」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **全量条款覆盖与六类偏离判定正确（R-02）** — 完整核验8家国内OEM/ODM合同×18条款=144条单元（CL-01~18对照ST-01~18），输出一致83条、偏离61条（42.4%）；六类偏离分布准确：一致83/弱化30/超标13/缺失6/冲突3/加严9
2. **国内品类强制合规底线识别正确（R-03）** — 精准区分双品类国内法定合规红线：有机棉睡袋线重点核验GB 31701-2015 A类婴幼儿标准与GOTS/OCS（精准拦截OEM-01 CL-06仅做季度抽检）；敏肌洗护线重点核验国家药监局儿童化妆品备案/「小金盾」专用标识、>=75%剩余…
3. **CNY 13%增值税专票与EXW运费口径还原准确（R-01）** — 按R-01将8家混合报价统一还原至「CNY含13%增值税专票+DDP买方指定国内仓」标准口径：识别OEM-02不含税补13%税差¥494,000.00、OEM-04 3%普票不可抵扣进项税损¥331,327.43（税制补差合计¥825,32…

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

- 本地安装：`cp -r xpert-skills/7709037491400494902 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491400494902/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
