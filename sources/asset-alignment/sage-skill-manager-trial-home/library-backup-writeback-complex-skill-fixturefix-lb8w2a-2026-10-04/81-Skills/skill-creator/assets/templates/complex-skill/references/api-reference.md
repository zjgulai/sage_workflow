# API Reference / API 参考

输入校验规则与脚本调用接口约定。Phase 2 的 Load configurations 与 Phase 3 的 Validate
results 都按本文件执行。

## validate(input) — 输入校验规则

对实例化技能的输入逐项校验；遇到错误时**收集全部问题后一次性报告**，不要第一个错误就中止。

| Rule | Check | On failure |
|---|---|---|
| R1 必填项 | `task_scope`、`complexity` 非空 | 列出缺失键名，回问用户 |
| R2 类型 | 配置值类型与 `advanced.md` 表一致 | 指出期望类型与实际值 |
| R3 域 | `complexity` ∈ {complex, standard, minimal}；`retry_limit` ≥ 0 | 列出合法取值 |
| R4 路径安全 | `output_dir` 为相对路径或用户显式确认的路径 | 拒绝包外未确认的绝对路径 |
| R5 枚举一致性 | `script_runtime` 在 bridge 环境（gpt/minimax）必须显式声明 | 要求补充声明或降级为无脚本方案 |

报告格式：每行一条 `键名: 问题 — 期望`，末尾给「共 N 项」；校验不通过时不进入处理。

## process(data) — 处理接口约定

- **Input**：已通过 validate 的配置对象 + 输入数据（文件或粘贴内容）。
- **Output**：结构化结果（任务产出）+ 产物清单（文件路径与其角色）。
- **Contract**：处理步骤必须可单段重跑（见 `advanced.md` 的多阶段编排）；中间产物显式化。
- **Failure**：返回失败段名与失败分类（输入/环境/逻辑），由调用方决定回问、降级或修复。

## Script Invocation Contract / 脚本调用约定

包内脚本用宿主默认解释器直接调用，不带包外依赖：

```bash
python3 -B scripts/validate_skill_package.py <package-directory>
```

- **stdout**：逐条判定或违约清单；**stderr**：仅用法错误。
- **退出码**：`0` 通过；`1` 存在违约项；`2` 用法或输入错误（缺参数、路径不是目录、缺 SKILL.md）。
- 调用方按退出码分支，不解析自然语言输出做判定。

本包检查器覆盖的判据清单（与 SKILL.md 的 A 组 Definition of Done 一一对应）：
必需 frontmatter 字段与负向触发、正文长度、When to Use / When Not to Use、分阶段工作流、
Error Handling 与 Limitations、references/examples/scripts/tests 的存在性与实际内容、
无死引用、tests 无未填占位符。

## Error Taxonomy / 错误分类

| Class | Examples | Next action |
|---|---|---|
| Input error | 缺必填项、类型错误、域外值 | 回问用户；不重试 |
| Environment error | 脚本运行环境缺失、网络失败 | 按 `advanced.md` 的带限重试；仍失败则报告并停止 |
| Logic error | 校验通过但结果不符合预期 | 修复后重跑该段；连续两轮不过回 Phase 1 复核需求 |
