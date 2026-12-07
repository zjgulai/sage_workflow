# Advanced Usage / 高级用法

配置项清单、多阶段编排与错误重试样例。Phase 2 的 Load configurations 步骤按此表解析和
校验配置；失败分支见 SKILL.md 的 Phase 2。

## Configuration Options / 配置项清单

在实例化技能时声明下列配置；缺省值只用于可逆项，影响结果的项缺失时必须回问。

| Key | Type | Required | Default | Meaning / 边界 |
|---|---|---|---|---|
| `task_scope` | string | yes | — | 一句话的任务范围；空值或超过 200 字符视为未澄清 |
| `complexity` | enum: complex\|standard\|minimal | yes | — | 与正文规模联动；选 complex 时本模板的目录与工作流判据全部生效 |
| `reference_limit` | int ≥ 1 | no | 3 | 允许加载的参考文档数上限；超过时先精简再加载 |
| `script_runtime` | string (e.g. python3, node) | no | host default | 目标脚本的运行环境；bridge 环境（gpt/minimax）下必须显式声明 |
| `retry_limit` | int ≥ 0 | no | 1 | 单步失败后的重试次数上限；`0` 表示失败即报告 |
| `output_dir` | relative path | no | current dir | 产出落盘目录；不得使用包外绝对路径 |
| `dry_run` | bool | no | false | true 时只做校验与计划，不落盘、不执行脚本 |

## Multi-phase Orchestration / 多阶段编排

多阶段执行的关键约定：

1. **段间产物显式化**：每个阶段结束时把产出写清（文件或结构化对象），下一阶段只读该产出。
2. **单段重跑**：记录每段的输入摘要（哈希或计数），失败重跑时跳过输入未变的段。
3. **阶段门**：本模板的 Phase 1→2→3 就是一道门——Phase 1 未产出任务陈述与约束清单时，
   不进入 Phase 2。实例化技能应保留同样的门，而不是把所有阶段合并成一口气执行。

## Error Retry — Example / 重试样例

真实可跑的带限重试样例（标准库实现）：

```python
import time


def run_with_retry(step, retry_limit=1, backoff_seconds=5):
    """Run one step with a bounded retry.

    Returns (ok, result_or_error). Retries only environment-class errors;
    input errors must be raised back to the caller, not retried.
    """
    attempt = 0
    while True:
        try:
            return True, step()
        except ValueError as exc:          # input error: do not retry
            return False, f"input error: {exc}"
        except OSError as exc:             # environment error: bounded retry
            if attempt >= retry_limit:
                return False, f"environment error after {attempt + 1} attempt(s): {exc}"
            attempt += 1
            time.sleep(backoff_seconds)
```

用法要点：

- `retry_limit` 默认为 1：一次重试后仍失败即报告，与 SKILL.md 的 Execution Failed 分支一致。
- `ValueError`（输入类）不重试——重试输入错误永远不会成功。
- 每次重试前等待 `backoff_seconds`；不要用忙循环。

## Performance Tuning / 性能说明

- 参考文档只在对应阶段加载（渐进式披露），避免一次读入全部 references。
- 处理大输入时分块读取，先读计数与头部再决定是否全量处理。
- 校验先于处理：把失败挡在校验层，比在处理中途失败便宜得多。
