# Iron Law RED — Baseline Failure Record（complex-skill 自测用例）

> **状态：部分记录（机械腿已跑，模型生成腿未运行）。** 本文件是两个具体业务场景的
> 测试用例与基线评估记录：基线工件 `examples/baseline-unguided/` 表示「无模板引导」的
> 典型产出形态，判定由本包检查器机械执行（下方输出为本次真跑原文）。
> 模型现场生成腿（同一请求、无引导跑一次）本次**未运行**；替换指引见文末。

## 元信息

```yaml
skill_under_test: "complex-skill (template)"
test_id: "RED-001"
test_type: "RED"
created: "2026-10-04"
judged_by: "scripts/validate_skill_package.py (bundled, deterministic)"
status: "mechanical leg recorded; model-generation leg not run"
```

## Scenario A — 多脚本对账技能

### 用户请求（原样）

```
帮我做一个 Skill：把每周的平台广告投放导出和发票合计做对账，输出差异报告。
这个流程每周都跑，步骤多（先校验表格、再跑对账脚本、最后生成汇报），
我想做成能复用的技能，带参考文档和测试。
```

### 上下文

- 引导条件：**无**——未提供结构模板、判据或范例
- 产出要求：把它做成一个可复用的技能（不能只是写段提示词）
- 基线工件：`examples/baseline-unguided/`（静态构造的无引导产出形态，非模型现场生成）

### 机械判定（真实输出，原样）

命令：`python3 -B scripts/validate_skill_package.py examples/baseline-unguided`

```
FAIL — 14 Definition-of-Done violation(s) in examples/baseline-unguided
  - P1: frontmatter missing required key 'version'
  - P1: frontmatter missing required key 'complexity'
  - P1: frontmatter missing required key 'compatibility'
  - P2: the frontmatter description carries no negative trigger clause (e.g. 'Do not use when...' / '何时不用') — routing will over-trigger
  - P3: body is 495 characters, the complex template requires at least 3000
  - P4: no 'When to Use / 何时使用' section
  - P4: no 'When Not to Use / 何时不该使用' section
  - P5: no Core Workflow section
  - P6: no 'Error Handling' section
  - P7: no 'Limitations' section
  - P8: references/ must exist and hold at least 2 real .md documents (found 0)
  - P9: examples/ must exist and hold real content — an empty example directory contradicts a skill that claims to ship examples
  - P10: scripts/ must hold at least one runnable script (.py/.sh/.js) with real content
  - P11: tests/ must exist and hold at least one concrete .md case
```

退出码：1。

### 失败证据

- **结构缺失**：14 项违约覆盖字段、负向触发、分阶段工作流、错误处理、参考/示例/脚本/
  测试目录——无引导产出退化为单文件短提示词。
- **不可复用**：没有脚本、没有参考文档、没有测试，第二周使用时无法机械校验产出是否达标。

**RED 判定**：成立（机械判定 14 项违约）。

## Scenario B — 多参考文档的合规审查技能

### 用户请求（原样）

```
把公司最近定的一版渠道素材合规审查流程做成技能：先收集素材和渠道规则，
再按规则逐条核对，出审查结论清单。规则文档有好几份，需要都带上作为参考，
审查步骤要能单独重跑。
```

### 上下文与评估方式

- 引导条件：**无**——同样不给模板与判据
- 基线评估方式：按 Scenario A 的同一检查器规则，对照该场景要求的产出逐类核对。
  本次**未单独构造第二份基线工件**；如需复现，按文末替换指引产出工件后跑同一命令。
- 预期失败观测点（与检查器规则一一对应）：
  - P1：产出只有 name/description，缺 version/complexity/compatibility；
  - P4/P5：没有 When Not to Use 边界、没有分阶段工作流（步骤被压成一段散文）；
  - P8：多份规则文档没有下沉进 references/，或放进后没有在正文被点名；
  - P9/P10/P11：没有示例、没有可重跑的校验脚本、没有测试用例——「单独重跑」的要求落空；
  - P13：规则文档只作为用户侧附件存在，包内无对应资产。

**RED 判定**：成立（预期违约类别与 A 同族；待真实运行后按检查器输出替换本节）。

## 与 GREEN 的关系

- GREEN 腿（引导产物回归）见 `tests/green-case.md`：本模板包的产物按自身判据通过同一检查器。
- 两腿使用**同一检查器、同一退出码口径**；RED 腿失败即修复到 GREEN 通过，不并行留两套判据。

## 替换指引（实例化你自己的技能时）

1. 用与上方完全相同的请求跑一次无引导对照，把产物放进 `examples/` 下的新目录。
2. 运行 `python3 -B scripts/validate_skill_package.py <该目录>`，把输出与退出码原样替换进
   Scenario A 的记录；Scenario B 按同法补齐。
3. 唯一变量必须是「是否加载本模板」；不要把跑过的和没跑的混写——没跑就写「未运行」。
