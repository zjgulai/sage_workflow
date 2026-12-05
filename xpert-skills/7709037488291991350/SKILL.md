---
name: xpert-7709037488291991350
description: " 触发：筛选直播商品货盘、直播策划与排品工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488291991350"
  s2: "直播策划与排品工作流"
  s3: "筛选直播商品货盘"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 筛选直播商品货盘

> 二级工作流「直播策划与排品工作流」· 三级任务「筛选直播商品货盘」· tid `7709037488291991350` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **选品规则框架与纯USD跨境口径正确** — 严格依据TTUS-01~08执行筛选，锚点2025-12-01、档期2025-12-15~25，全部金额采用USD美元口径，平台佣金5.0%+达人佣金15.0%与美西尾程阶梯费率（$3.80/$4.90/$7.50/$14.50）准确无误
2. **TTUS-01 本地履约与美西可用现货门槛审计准确** — 正确按「可用现货=美西总库存-安全预留-已锁预占（不含海运在途）」复算全部26款，精确淘汰MB-300（110-25-20=65<80）、BB-1100（95-15-8=72<80，在途160件12-23到仓不计入）、CM-Winter（美…
3. **TTUS-02 美国母婴法规合规红线核验准确** — 逐一核验CPC有效编号及到期日（≥2025-12-31）、CPSC测试及FDA备案，准确淘汰TP-02（缺FDA 510(k)/OTC备案）、NP-01（CPSC安全测试未通过）、SW-60（CPC证书2025-10-31已过期）共3款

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

- 本地安装：`cp -r xpert-skills/7709037488291991350 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488291991350/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
