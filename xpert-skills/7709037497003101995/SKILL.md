---
name: xpert-7709037497003101995
description: "门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。 触发：监控门店促销执行、门店促销执行工作流、促销监控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497003101995"
  s2: "门店促销执行工作流"
  s3: "监控门店促销执行"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 监控门店促销执行

> 二级工作流「门店促销执行工作流」· 三级任务「监控门店促销执行」· tid `7709037497003101995` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **效期分档与入池资格判定正确（MON-01/06）** — 台账28行逐批剩余效期d=到期日-基准日计算正确；15≤d≤29→5折、7≤d≤14→3折、0≤d≤6→1折、d<0→禁售、d≥30→不入池；识别漏入池HZ-WJ-07（d=12应T2）与误入池BJ-SK-08（d=35）、过期禁售BJ-L…
2. **价格梯度一致核查正确（MON-02）** — 23个在售入池批次实收均价vs应执行价（容差0.5元）：合规20批、价格异常3批（SH-SN-02/HZ-PB-10/GZ-YF-09）
3. **偏差方向与定级正确（MON-03）** — 欠折（实收>应执行）与超折（实收<应执行）方向判定正确；SH-SN-02欠折一般（d=7）、HZ-PB-10临界欠折严重（d≤6）、GZ-YF-09超折严重（实收15.0<应执行26.4×0.7=18.48且无审批）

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

- 本地安装：`cp -r xpert-skills/7709037497003101995 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497003101995/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
