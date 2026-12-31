---
title: 豆包模拟作答与优化闭环方案
doc_type: workflow
module: xpert
topic: simulation-boundary
status: stable
created: 2026-11-29
updated: 2026-12-17
owner: self
source: human+ai
---

# 豆包模拟作答与优化闭环方案

## 定位与红线

- 模拟者 = SWE-2 Max，代答豆包 2.1 Pro。用途是**压力测试 + 难度预测下限 + 题目缺陷发现**，不是真机校准，更不是提交证据。
- 我通过 ≠ 豆包能过；我失分 ≠ 豆包会失分。真实评级只能来自独立豆包 2.1 Pro 高推理实验。
- 所有模拟产物必须显式标注「【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】」。
- **2026-12-17 修订：模拟产物禁止写入 answer.json 豆包区，禁止进入平台表单。** 这条取代此前“直接填答案草稿豆包空白字段”的旧决策。原因是六题返修已证明：只要模拟内容进入 answer.json，就可能被误当正式实验证据提交。

## 允许的用途

1. 压力测试题目是否能区分能力。
2. 发现附件缺数据、rubric 不可达、口径歧义、输入泄漏等题目缺陷。
3. 预测难度和失分结构，辅助决定是否返修。
4. 在真实豆包实验前检查输入附件是否足以作答。

## 禁止用途

1. 禁止作为「豆包输出文本」。
2. 禁止作为「豆包输出附件」。
3. 禁止填入 answer.json 豆包区 83–91 行。
4. 禁止上传到平台表单。
5. 禁止只删除「模拟」字样后冒充真实实验。
6. 禁止用模拟结果填写评级、评价、耗时、模型版本确认。

## 存放边界

模拟产物只能放在：

```text
answers/<tid>/simulation/
```

或明确归档目录。禁止出现在：

```text
answers/<tid>/attachments/
answers/<tid>/deliverables/
answers/<tid>/doubao_output/
answer.json 豆包区
平台表单
```

提交前 `simulation/` 可以保留作历史证据，但其中任何文件名、正文、摘要不得被 answer.json 豆包区引用。

## 每题流水线（防泄漏两阶段）

### 阶段1·盲答（禁读 golden/steps/rubrics）

- 输入：`answers/<tid>/attempt_input/prompt.txt`（仅提示词原文）+ `attachments/` 全部文件。
- 产出：
  - `answers/<tid>/simulation/attempt_answer.md`（模拟回答全文）
  - `answers/<tid>/simulation/attempt_deliverable.xlsx`（模拟交付物）
- 纪律：阶段1完成并落盘后，才允许读 answer.json 的评分标准节。

### 阶段2·评分与归因

- 对照 10 条 rubrics 逐条判：达标 / 部分达标 / 不达标 + 失分原因。
- 失分归因三类：
  - A=题目缺陷（附件缺数据 / rubric不可达 / 口径歧义 / 输入泄漏 → 修题）
  - B=真实能力边界（保留为区分度判据）
  - C=表达问题（不改题）
- 产出：`simulation/self_score.json`（rubric逐条判定+归因+建议动作）。

### 阶段3·修订闭环（仅当出现 A 类缺陷）

- 修 `attachments/` 或 `spec.json` → 重跑 `gen_task_answer.py` → 可选重跑阶段1。
- 循环上限 2 轮；仍不稳定则记录遗留问题上报。

### 阶段4·记录与交接

- 模拟结论只写入 `simulation/` 和必要的复盘记录。
- 不填 answer.json 豆包区。
- 若历史 answer.json 已存在模拟内容，必须在提交前清空并用真实豆包实验结果替换。
- 真实豆包实验完成后，可对比模拟预测与真实结果，但对比结论写入复盘，不覆盖真实证据。

## 与真实豆包实测的对接

- 真实实验契约见 `answers/_shared/DOUBAO_IO.md`。
- 真实输出替换的是空白的 answer.json 豆包区，不是“清理后的模拟文本”。
- 对比维度：逐 rubric 判定差异、预测评级 vs 实际评级、失分归因吻合度。
- 对比结果反哺后续批次的难度校准，但不改变本次真实评级。

## 提交前检查

```text
[ ] answer.json 不含「模拟作答」「SWE-2代答」「非真实豆包」字样
[ ] 豆包区 83–91 行全部来自真实实验
[ ] doubao_output/ 与 simulation/ 无同名结果文件混用
[ ] simulation/ 仅作备查，未被表单引用
```
