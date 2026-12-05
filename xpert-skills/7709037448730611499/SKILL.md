---
name: xpert-7709037448730611499
description: " 触发：监控品牌舆情信号、舆情与危机沟通工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448730611499"
  s2: "舆情与危机沟通工作流"
  s3: "监控品牌舆情信号"
  experts: ["AGT-029", "AGT-043"]
  source: xpert-answer-pack
---
# 监控品牌舆情信号

> 二级工作流「舆情与危机沟通工作流」· 三级任务「监控品牌舆情信号」· tid `7709037448730611499` · 隶属专家 AGT-029, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **信号清洗口径与总量复算准确** — 严格按SIG-02口径计算有效净总声量=原始采集-重复抓取-水军灌水=有效正面+有效中性+有效负面；全周期原始19,004条、剔除重复863+水军1,400（合计无效2,263条）、有效净总16,741条、有效负面1,578条（净负面率9.…
2. **D01~D23分平台基线均值与标准差准确** — 准确取D01~D23（2026-05-19~06-10，23天）计算6大平台均值与样本标准差（STDEV）：小红书负面10.04±3.07、抖音10.04±3.08、微博9.04±3.08、天猫问大家9.04±2.98、京东评价9.04±2…
3. **水军与低基数边界拦截判定正确** — 精准识别并拦截2项关键边界误报：D15（06-02）微博原始405条含268水军+26重复（未清洗Z高达58.87），清洗后净总111（Z_Total=1.09）、负面9（Z_Neg=-0.01）判正常；D19（06-06）黑猫投诉由2增至…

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

- 本地安装：`cp -r xpert-skills/7709037448730611499 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448730611499/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
