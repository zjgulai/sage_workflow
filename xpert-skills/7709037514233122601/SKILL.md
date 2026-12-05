---
name: xpert-7709037514233122601
description: "直播场控运营工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次从商品链接配置、直播中实时监控（流量/转化/内容/异常）到场后复盘归档的全链路场控动作。 触发：监控直播在线流量、直播场控运营工作流、直播场控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233122601"
  s2: "直播场控运营工作流"
  s3: "监控直播在线流量"
  experts: ["AGT-033", "AGT-030"]
  source: xpert-answer-pack
---
# 监控直播在线流量

> 二级工作流「直播场控运营工作流」· 三级任务「监控直播在线流量」· tid `7709037514233122601` · 隶属专家 AGT-033, AGT-030 · 状态 ready

## 技能说明

直播场控运营工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次从商品链接配置、直播中实时监控（流量/转化/内容/异常）到场后复盘归档的全链路场控动作。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与输入口径正确** — 正确识别本题为2025-11-10~2025-11-11双11大促，抖音/天猫/快手各4场共12场；每场240分钟、49个5分钟采样点，总计588点
2. **场次目标匹配与三指标达成率计算** — 逐场使用附件03平台×时段目标；UV/平均在线/峰值达成率=实际÷目标×100%；关键值如DY-D11-1111-MOR为85.9%/76.4%/82.0%，KS-D11-1111-AFT为76.0%/82.3%/88.2%
3. **综合预警档与边界判定正确** — 综合预警取三指标最高严重度；达标6场、黄色3场、红色3场；红色为DY-D11-1111-MOR、KS-D11-1111-AFT、KS-D11-1111-EVE，黄色为DY-D11-1111-AFT、TM-D11-1111-AFT、KS-D1…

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

- 本地安装：`cp -r xpert-skills/7709037514233122601 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233122601/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
