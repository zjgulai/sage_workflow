# Sample Usage — End-to-End Walkthrough

一个完整的使用示例：把一份具体需求按本模板的 Phase 1–3 走完，得到可交付的技能包，
并用包内检查器做机械校验。示例中的产出为演示值，落地时替换为你的真实内容。

## Step 0 — Input / 输入

用户请求（原样）：

```
把每周的平台广告投放导出和发票合计做对账，输出差异报告。流程每周都跑、步骤多
（先校验表格、再跑对账脚本、最后生成汇报），做成能复用的技能，带参考文档和测试。
```

## Phase 1 — Analysis（产出）

- 任务陈述：`每周对账：校验导出表 → 跑对账 → 生成差异报告`。
- 复杂度判定：complex（多步骤 + 脚本 + 多参考文档）。
- 约束清单：宿主支持脚本执行；无外部网络依赖；产出目录为相对路径。
- 失败分支（若需求超范围，如要跨系统编排）：按 Limitations 说明并给裁剪方案。

## Phase 2 — Preparation（产出）

- 复用的模式（来自 `references/patterns.md`）：Pattern 1 输入校验、Pattern 3 错误处理、
  Pattern 4 渐进式披露。
- 填好的配置项表（节选，字段定义见 `references/advanced.md`）：

| Key | Value |
|---|---|
| task_scope | 每周广告投放与发票对账 |
| complexity | complex |
| reference_limit | 3 |
| script_runtime | python3 |
| retry_limit | 1 |
| output_dir | out/ |
| dry_run | false |

- 校验结果：全部通过（规则 R1–R5 见 `references/api-reference.md`）。

## Phase 3 — Execution（产出）

### 目标技能包结构（产出物）

```
weekly-ads-reconciliation/
├── SKILL.md
├── references/
│   ├── reconciliation-rules.md    # 对账规则与阈值
│   └── report-format.md           # 差异报告格式
├── scripts/
│   └── reconcile.py               # 对账脚本（可单独重跑）
├── examples/
│   └── sample-week.md             # 一周样例与预期输出
└── tests/
    └── red-case.md                # 基线失败记录
```

### 产出的 SKILL.md（节选骨架）

```markdown
---
name: weekly-ads-reconciliation
description: |
  每周对账：校验广告导出表、跑对账脚本、生成差异报告。
  触发词：对账、差异报告、投放与发票核对。
  何时不用：一次性手工核对、与对账无关的报表美化。
version: "1.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
---

## Core Workflow

### Phase 1: Validate
- 输入：导出的 CSV + 发票合计表
- 产出：字段校验报告；失败时列出缺项并回问

### Phase 2: Reconcile
- 运行 scripts/reconcile.py（可单独重跑）
- 产出：逐 campaign 的差异表

### Phase 3: Report
- 应用 references/report-format.md 的格式
- 产出：差异报告 + 未决项清单
```

### 机械校验（真实输出，原样）

先跑无引导基线（RED 对照，完整输出见 `tests/red-case.md`）：

```
FAIL — 14 Definition-of-Done violation(s) in examples/baseline-unguided
```

再跑本模板包自身（GREEN 标定物，完整输出见 `tests/green-case.md`）：

```
PASS — . satisfies the complex template's Definition of Done
```

退出码：0。

## Output Summary / 输出小结

| 阶段 | 交付物 | 复核方式 |
|---|---|---|
| Phase 1 | 任务陈述 + 约束清单 + 复杂度判定 | Phase 2 门：三者齐备才进入下一阶段 |
| Phase 2 | 模式清单 + 填好的配置项表 | 校验规则表逐项核对 |
| Phase 3 | 目标技能包 + 校验输出 | 检查器退出码为 0；业务正确性按实例的 Runtime Task DoD 另测 |

## 边界声明

- 本示例演示的是**模板的引导过程与机械校验**；示例产出的业务正确性需按实例自己的
  Runtime Task DoD 验证，模板不作担保。
- 模型现场生成腿本次未运行：真实使用时按 `tests/red-case.md` 与 `tests/green-case.md`
  的替换指引补上你自己环境的运行记录。
