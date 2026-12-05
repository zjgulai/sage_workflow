---
name: xpert-7709037477776559908
description: " 触发：配置门店促销价格、门店促销执行工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477776559908"
  s2: "门店促销执行工作流"
  s3: "配置门店促销价格"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 配置门店促销价格

> 二级工作流「门店促销执行工作流」· 三级任务「配置门店促销价格」· tid `7709037477776559908` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审核口径与判定规则锁定正确** — 审核对象=批量改价单PC-20260116-B01共32行（10SKU×4店部分组合）；T0=2026-01-09 18:00；核准窗口=2026-01-16 00:00~01-23 23:59（192.0h）；同城同价组=杭州{H1,H2…
2. **生效时间窗核验正确** — 违规3行：行15生效起2026-01-14早于窗口起点（窗外→驳回）；行12时长192.0h>168h上限（退回）；行24时长6.0h<24h下限（退回）；提前量全部满足（最小102h≥72h）
3. **折扣率门槛判定正确** — 折扣率=促价/原价；奶粉带宽[0.85,0.95]、其他品类[0.65,0.95]；行06奶粉0.802<0.85破价→驳回；行07奶粉0.956>0.95让利不足→退回；通过行折扣率均落在品类带宽内（0.690~0.912）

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

- 本地安装：`cp -r xpert-skills/7709037477776559908 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477776559908/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
