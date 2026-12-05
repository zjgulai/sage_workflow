---
name: xpert-7709037405202779945
description: "销售订单与回款工作流是「销售与回款」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"新客户授信申请或大促下单触发\"启动，编排原子Skill并交付\"形成可审计的信用核查与授信结论\"。 触发：检查客户信用额度、销售订单与回款工作流、信用专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037405202779945"
  s2: "销售订单与回款工作流"
  s3: "检查客户信用额度"
  experts: ["AGT-025", "AGT-040"]
  source: xpert-answer-pack
---
# 检查客户信用额度

> 二级工作流「销售订单与回款工作流」· 三级任务「检查客户信用额度」· tid `7709037405202779945` · 隶属专家 AGT-025, AGT-040 · 状态 ready

## 技能说明

销售订单与回款工作流是「销售与回款」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"新客户授信申请或大促下单触发"启动，编排原子Skill并交付"形成可审计的信用核查与授信结论"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **NR-01资质否决执行完整** — 对13家客户逐项核验NR-01四项底线（执照有效/经营范围覆盖+食许/成立年限≥类型门槛2/3/2年/无未了结失信涉诉经营异常处罚），正确识别C03（成立1.5年<2年）、C11（经营范围不含母婴）、C13（失信未了结）为拒绝
2. **NR-02授信额度测算准确** — 批准额度=min(申请额度,注册资本×25%,预计年采购额×50%,同类客户授信额度中位数×120%)，10家批准额度与测算一致
3. **NR-03账期与NR-06优质条款适用正确** — 账期按min(申请,类型上限门店30/经销商45/电商30天)执行；C09国资控股适用优质条款账期上限放宽至45天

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

- 本地安装：`cp -r xpert-skills/7709037405202779945 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037405202779945/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
