---
name: xpert-7709037440187715371
description: "经销商经营工作流是「渠道与经销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经销商招募、协议签约、进销存监控、返利核算与网络优化的全周期经营管理。 触发：监控经销商进销存、经销商经营工作流、渠道经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037440187715371"
  s2: "经销商经营工作流"
  s3: "监控经销商进销存"
  experts: ["AGT-025"]
  source: xpert-answer-pack
---
# 监控经销商进销存

> 二级工作流「经销商经营工作流」· 三级任务「监控经销商进销存」· tid `7709037440187715371` · 隶属专家 AGT-025 · 状态 ready

## 技能说明

经销商经营工作流是「渠道与经销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经销商招募、协议签约、进销存监控、返利核算与网络优化的全周期经营管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三源口径统一与对账闭合** — 须将平台周销量、销售出库单、ERP库存台账统一到经销商×SKU粒度（240格），按库存恒等式逐格复算推算销量；动销容差max(2,3%)、出入库容差max(2,5%)；对账异常SKU共12格，健康度表对账异常数合计与明细对账标记数一致
2. **库存周转天数与周转率计算正确** — 周转天数=56×平均库存/期间销量，平均库存=Σ(期初+期末)/2按SKU加总；周转率=期间销量/平均库存；12家经销商周转天数范围38.0~119.4天
3. **呆滞判定与占比计算正确** — SKU粒度呆滞=周转天数>180天或期间销量=0且期末>0；经销商呆滞占比=呆滞SKU期末成本金额/全部期末成本金额；全网呆滞占比4.099634%，呆滞SKU格数15格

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

- 本地安装：`cp -r xpert-skills/7709037440187715371 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037440187715371/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
