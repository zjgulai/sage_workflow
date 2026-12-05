---
name: xpert-7709037530175278867
description: " 触发：测算市场进入成本、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037530175278867"
  s2: "目标市场进入工作流"
  s3: "测算市场进入成本"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 测算市场进入成本

> 二级工作流「目标市场进入工作流」· 三级任务「测算市场进入成本」· tid `7709037530175278867` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **测算口径与分项范围正确** — 以附件05 CR-01~08为准：基准币种人民币万元；汇率1 SAR=1.92元、1 USD=7.2元；进入投入=合规认证+物流首单+渠道保证金+营销首年四大分项；VAT垫资可抵扣单列资金占用不计损益；首批备货货款计入物流首单；补货由销售回…
2. **合规认证分项正确** — 附件01逐项换算加总：SABER纸尿裤认证3 SKU×9,375 SAR=5.40万、SFDA化妆品注册4 SKU×6,250 SAR=4.80万、SASO食品接触检测3 SKU×7,812.5 SAR=4.50万、清真认证15,625 S…
3. **物流首单分项正确** — 附件02推导链：首批10 SKU共35,800件FOB货值=80.00万；海运12,222 USD×7.2=8.80万+保险0.40万→CIF=89.20万；关税=CIF×5%=4.46万；VAT=（CIF+关税）×15%=14.05万为可…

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

- 本地安装：`cp -r xpert-skills/7709037530175278867 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037530175278867/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
