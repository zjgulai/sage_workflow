---
name: xpert-7709037458021273385
description: "订单履约监控工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单承诺时效计算、履约节点监控、异常状态更新与延误识别的全链路时效管理。 触发：监控订单履约节点、订单履约监控工作流、履约监控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458021273385"
  s2: "订单履约监控工作流"
  s3: "监控订单履约节点"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 监控订单履约节点

> 二级工作流「订单履约监控工作流」· 三级任务「监控订单履约节点」· tid `7709037458021273385` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

订单履约监控工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单承诺时效计算、履约节点监控、异常状态更新与延误识别的全链路时效管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **订单×节点长表定位与订单覆盖闭合** — 按订单×节点长表4415条记录定位752笔订单在6节点链的当前节点分布（已完成685/在途62/待处理5），订单闭合差=0、记录闭合=Σ各订单节点行数
2. **计划时点超时判定复算** — 以基准时点2026-11-02 09:00为判定锚，按判定时点>计划完成时点复算超时：已到期4263条、超时439条、整体超时率10.297912%
3. **单元×节点超时率复算与阈值分档** — 8单元×6节点=48行复算超时率，最高F07×干线运输32.283465%触发严重线；预警线>18%命中4格、关注线>10%命中16格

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

- 本地安装：`cp -r xpert-skills/7709037458021273385 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458021273385/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
