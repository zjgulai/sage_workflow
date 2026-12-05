---
name: xpert-7709037467601604388
description: " 触发：配置会员权益规则、会员体系与权益工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467601604388"
  s2: "会员体系与权益工作流"
  s3: "配置会员权益规则"
  experts: ["AGT-034", "AGT-039"]
  source: xpert-answer-pack
---
# 配置会员权益规则

> 二级工作流「会员体系与权益工作流」· 三级任务「配置会员权益规则」· tid `7709037467601604388` · 隶属专家 AGT-034, AGT-039 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **权益×等级矩阵完整且档位对齐** — 6类权益（E1月券/E2折扣/E3积分/E4免邮/E5生日礼/E6客服）×4级（L1普通/L2银卡/L3金卡/L4钻石）完整取值；等级Li对应档位i：L1满99减10/9.8折/1.0x/≥99元/20元券+200分/普通客服，L2满199…
2. **单调递增约束校验正确** — 逐项校验6类权益高等级不劣于低等级并给出方向：E1券面额10→20→40→80递增；E2让利率2%→5%→10%→15%递增（折扣率9.8→8.5折按反向数值校验）；E3倍率1.0x→3.0x递增；E4免邮门槛99→79→59→0元递减（反…
3. **月券与升级券成本推导正确** — 月券人均年成本=面额×40%核销率×12次：L1 10×0.4×12=48、L2 20×0.4×12=96、L3 40×0.4×12=192、L4 80×0.4×12=384；升级券成本池=年度升级人次×(月券面额×3)×40%：L2 50…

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

- 本地安装：`cp -r xpert-skills/7709037467601604388 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467601604388/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
