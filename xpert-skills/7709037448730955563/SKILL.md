---
name: xpert-7709037448730955563
description: "商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。 触发：核验合同主体权限、商业合同与争议工作流、法务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448730955563"
  s2: "商业合同与争议工作流"
  s3: "核验合同主体权限"
  experts: ["AGT-043"]
  source: xpert-answer-pack
---
# 核验合同主体权限

> 二级工作流「商业合同与争议工作流」· 三级任务「核验合同主体权限」· tid `7709037448730955563` · 隶属专家 AGT-043 · 状态 ready

## 技能说明

商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **PA-06国内CNY币种确认与含税总额还原正确** — 明确全部16份合同均为国内CNY人民币本位币（折算系数1.0000，区别于跨境外币），报批总额¥10,172,000.00；精准识别CT-Q2-01（¥920,000→¥1,039,600，+¥119,600）与CT-Q2-03（¥310,…
2. **PA-01我方及相对方主体资质适格性校验准确** — 对照附件02核验我方4个主体与16家相对方资质，精准检出2份PA-01不通过：CT-Q2-10（我方成都春熙分公司筹建未备案无签约资格+相对方成都宏图装饰二级施工资质于2026-02-28过期）与CT-Q2-15（相对方北京安盾列入经营异常…
3. **PA-02 POA有效期闭区间与离职撤销失效核验准确** — 准确判定PA-02不通过2项：CT-Q2-06（拟签署日2026-04-22超出POA-2026-005到期日2026-04-15共7天，属授权过期）与CT-Q2-12（唐若琳2026-03-25离职致POA-2026-009撤销）；同时正…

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

- 本地安装：`cp -r xpert-skills/7709037448730955563 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448730955563/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
