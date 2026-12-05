---
name: xpert-7709037473921257279
description: " 触发：创建商品主数据、商品主数据维护工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473921257279"
  s2: "商品主数据维护工作流"
  s3: "创建商品主数据"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 创建商品主数据

> 二级工作流「商品主数据维护工作流」· 三级任务「创建商品主数据」· tid `7709037473921257279` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **合同首单与金额勾稽正确** — 明确合同PC-2026-0188、供应商S-10237、SKU=BB-DIA-M052、首单12,000包、箱规24包/箱共500箱；含税单价33.90=不含税30.00+13%税额3.90；不含税360,000+税额46,800=含税40…
2. **保质期与物流参数勾稽正确** — 生产日期2026-02-18、到期2029-02-17共1,095天；2026-03-18到货剩余1,067天=97.4%，高于90%门槛；单箱体积0.046872m³、500箱23.436m³、总毛重4,400kg、20托×25箱=500…
3. **EAN-13校验位算法与包装层级正确** — 销售单元前12位697580130052：奇数位和27、偶数位和19、加权和27+3×19=84、校验位6，完整码6975801300526；箱码6975801300533校验位3；1箱=24包，单元码与箱码不得互换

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

- 本地安装：`cp -r xpert-skills/7709037473921257279 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473921257279/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
