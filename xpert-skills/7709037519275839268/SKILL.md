---
name: xpert-7709037519275839268
description: " 触发：更新订单处理状态、交易异常处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519275839268"
  s2: "交易异常处理工作流"
  s3: "更新订单处理状态"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 更新订单处理状态

> 二级工作流「交易异常处理工作流」· 三级任务「更新订单处理状态」· tid `7709037519275839268` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审计口径与总量对账准确** — 正确锁定快照2026-01-22 20:00 CST、人民币CNY口径与UPD-01~08顺序；50笔订单总金额67,666 CNY、允许更新22笔(29,514元)/执行回滚6笔(3,270元)/拦截-强制回滚5笔(6,135元)/拦截-…
2. **UPD-01基础状态机合法性校验准确** — 依据附件05合法状态转移矩阵精准拦截全部3笔非法转移（2,039 CNY）：CN202601045（待审核→已发货跨级直跳）、CN202601046（已取消→已锁库终态重启）、CN202601047（已发货→待配货逆向回退）
3. **UPD-02风控维权锁定与取消边界判定准确** — 精准识别附件04全部4笔锁定订单，拦截3笔试图正向推进的锁定单（CN202601021退款维权锁定、CN202601030退款维权锁定、CN202601048高风险欺诈冻结，主因UPD-02共3笔/4,555 CNY），同时正确判定CN20…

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

- 本地安装：`cp -r xpert-skills/7709037519275839268 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519275839268/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
