---
name: xpert-7709037491399659318
description: "商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。 触发：核验合同主体权限、商业合同与争议工作流、法务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399659318"
  s2: "商业合同与争议工作流"
  s3: "核验合同主体权限"
  experts: ["AGT-043"]
  source: xpert-answer-pack
---
# 核验合同主体权限

> 二级工作流「商业合同与争议工作流」· 三级任务「核验合同主体权限」· tid `7709037491399659318` · 隶属专家 AGT-043 · 状态 ready

## 技能说明

商业合同与争议工作流是「法务与合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业合同从起草、条款审查、风险识别、签署权限核验、修改谈判到履约争议处理的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与CA-01~CA-08逐项覆盖完整性** — 对15份跨境合同（XCT-01~XCT-15）逐份执行CA-01~CA-08全部8条规则判定，逐项明细完整覆盖15×8=120行（含通过、不适用与17项不通过记录），无漏合同或漏规则
2. **境外签约主体与合作方存续适格性核验（CA-01）** — 交叉核对附件02我方4主体与17家境外合作方存续/KYC/制裁状态，精准拦截XCT-15合作方CP-15（Emerald Isle Cargo & Customs Ltd.）因Suspended(停业/税务异常)、KYC过期(2026-05…
3. **英文POA台账、海牙公证与在职调岗核验（CA-02）** — 以附件03 14份英文POA台账与附件04 14人组织名册交叉比对（识别Revoked与Pending噪声），准确判定XCT-13因墨西哥海外进口代理>=100万CNY缺Apostille海牙公证且何文博已于2026-06-15跨区调岗(原…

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

- 本地安装：`cp -r xpert-skills/7709037491399659318 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399659318/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
