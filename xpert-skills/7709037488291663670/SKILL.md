---
name: xpert-7709037488291663670
description: "媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与事实核验的全生命周期管理。 触发：核验媒体材料事实、媒体关系工作流、PR专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488291663670"
  s2: "媒体关系工作流"
  s3: "核验媒体材料事实"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 核验媒体材料事实

> 二级工作流「媒体关系工作流」· 三级任务「核验媒体材料事实」· tid `7709037488291663670` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与事实核验的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件05 V-01~V-08为准：核验单元=附件01全部24行；基准日2025-11-25、数据窗口2025-11-08~11-21；处理顺序=披露分级扫描→数据比对→术语口径→无编号宣称→分级；结论三级取最重级别（不可披露>需修正>可发…
2. **GMV与增速数据比对** — 3处GMV/增速错误全部识别并给出正确值：A-02 560万/52%→486万美元/+44.6%（D-01/D-02）、A-03 TikTok 78万/95%→62万/+87.9%（D-13）、D-04退款率8.9%→12.2%（D-06）
3. **公司/用户/达人/排名数据比对** — 5处非GMV数据错误全部识别：A-01员工150→约120人（D-28）、B-03 BSR第一→第3（D-25）、B-04达人312→214位（D-22）、B-01币种换算4.9亿→约3,451万元（D-01/D-27）、A-04'领跑'误…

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

- 本地安装：`cp -r xpert-skills/7709037488291663670 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488291663670/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
