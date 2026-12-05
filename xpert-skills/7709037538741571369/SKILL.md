---
name: xpert-7709037538741571369
description: " 触发：计算交易欺诈评分、交易反欺诈工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538741571369"
  s2: "交易反欺诈工作流"
  s3: "计算交易欺诈评分"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 计算交易欺诈评分

> 二级工作流「交易反欺诈工作流」· 三级任务「计算交易欺诈评分」· tid `7709037538741571369` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评分规则与口径锁定完整** — 正确写出并应用FX-01~12全部12项特征判定公式与权重（FX-01=25/FX-02=20/FX-03=15/FX-04=15/FX-05=20/FX-06=10/FX-07=30/FX-08=20/FX-09=10/FX-10=35/…
2. **多币种多时区金额口径复算正确** — 正确执行实付USD=商品USD+国际运费USD+（DDP模式已代缴关税）、实付CNY=实付USD×7.20、实付原币=实付CNY÷附件03汇率、目的国当地时间=下单UTC+收货国时区偏移（含夏令时）的换算链
3. **关税申报与退税欺诈判定准确** — 正确复算关税实缴=max(0,申报货值USD-免税额度)×税率；识别拆单避税组1组（买家BB-X-10008于2025-11-15美国2笔、申报400+400=800恰=免税额、组内每笔<免税额且合计≥免税额）；FX-07命中3笔、FX-0…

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

- 本地安装：`cp -r xpert-skills/7709037538741571369 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538741571369/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
