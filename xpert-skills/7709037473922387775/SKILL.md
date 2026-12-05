---
name: xpert-7709037473922387775
description: " 触发：发布门店排班计划、门店排班与工时工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473922387775"
  s2: "门店排班与工时工作流"
  s3: "发布门店排班计划"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 发布门店排班计划

> 二级工作流「门店排班与工时工作流」· 三级任务「发布门店排班计划」· tid `7709037473922387775` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **场景边界与口径基准正确** — 准确锁定国内 2 直营旗舰店（SH-S01 上海旗舰店 15 人、CD-S01 成都旗舰店 13 人，共 28 人×7 天=196 条记录）常态周 2025-11-17~2025-11-23，全部按人民币 CNY 口径核算；明确 48h 签…
2. **Gate 1 劳动合规清零与边界判例准确** — 精准检出 2 处硬违规：SH-S01 E04(陈思琪) 11-18 E(22:30)接 11-19 M(09:00)间隔 10.5h<11.0h（L3）；CD-S01 E23(潘子轩)周工时 48.0h 含 8.0h 加班但审批台账无已批加…
3. **Gate 2 核心槽位零缺口核验准确** — 完成 2 店×7 天×6 项核心槽位共 84 个检查点核验：83/84 达标，精准定位唯一缺口为 CD-S01 2025-11-22(周六)晚间收银（CSH_EVE）实配 0 人 < 最低 1 人（E22 当日合法调休 LV、E24 休 O…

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

- 本地安装：`cp -r xpert-skills/7709037473922387775 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473922387775/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
