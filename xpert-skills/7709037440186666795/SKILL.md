---
name: xpert-7709037440186666795
description: " 触发：检验业务控制执行、内部控制与审计工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037440186666795"
  s2: "内部控制与审计工作流"
  s3: "检验业务控制执行"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 检验业务控制执行

> 二级工作流「内部控制与审计工作流」· 三级任务「检验业务控制执行」· tid `7709037440186666795` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **总体界定与分层抽样正确** — 正确剔除作废5+红冲3得有效总体N=120；按PO不含税金额分S1≥¥100,000=10笔/S2[¥30,000,¥100,000)=45笔/S3<¥30,000=65笔；S1全查10+S2系统抽样15+S3系统抽样21，实际n=46；给…
2. **金额一致性判定与容差适用正确** — 三单金额=PO不含税/验收金额/发票不含税，取最大两两差D、相对率分母=三单最小金额；容差=率≤0.5%或（D≤¥200且率≤10%）；识别PO-2025-1014（D=¥1,200）、PO-2025-1021（D=¥1,500）为重要金额…
3. **品类数量核验正确** — 数量三方=PO订购/验收合格/发票数量，偏差率=最大两两差/最大数量；PO-2025-1018订500实收465偏差率7.0%判重要；PO-2025-1072实收408/订400偏差率约1.96%（或2.0%临界口径）判无偏差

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

- 本地安装：`cp -r xpert-skills/7709037440186666795 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037440186666795/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
