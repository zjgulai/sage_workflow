---
name: xpert-7709037534777757481
description: "销售订单与回款工作流是「销售与回款」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"新客户授信申请或大促下单触发\"启动，编排原子Skill并交付\"形成可审计的信用核查与授信结论\"。 触发：检查客户信用额度、销售订单与回款工作流、信用专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534777757481"
  s2: "销售订单与回款工作流"
  s3: "检查客户信用额度"
  experts: ["AGT-025", "AGT-040"]
  source: xpert-answer-pack
---
# 检查客户信用额度

> 二级工作流「销售订单与回款工作流」· 三级任务「检查客户信用额度」· tid `7709037534777757481` · 隶属专家 AGT-025, AGT-040 · 状态 ready

## 技能说明

销售订单与回款工作流是「销售与回款」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"新客户授信申请或大促下单触发"启动，编排原子Skill并交付"形成可审计的信用核查与授信结论"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **XB-01跨境资质否决执行完整** — 对8家客户逐项核验XB-01五项底线（注册文件有效/经营范围覆盖/成立≥2年/信用报告无未了结重大不良/保单有效承保），正确识别X06（保单已过期未续保）与X08（信用报告破产清算未了结）为拒绝
2. **XB-02授信额度测算准确** — 6家批准客户测算额度L0=min(申请额度,预计年采购额×50%)与测算一致
3. **XB-03信用保险覆盖率折算与条款分档正确** — 承保额度=min(L0×保单覆盖率,保额上限)，实际覆盖率按测算口径判定分档：≥80%优质（X01 90%/X07 85%）、60~80%标准（X02/X04 75%）、<60%从严（X03 57.1%/X05 50%）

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

- 本地安装：`cp -r xpert-skills/7709037534777757481 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534777757481/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
