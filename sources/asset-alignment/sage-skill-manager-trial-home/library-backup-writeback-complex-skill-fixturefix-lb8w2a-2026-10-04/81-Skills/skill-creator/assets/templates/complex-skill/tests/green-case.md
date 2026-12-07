# Iron Law GREEN — Guided-Build Record（机械回归，已跑）

> **状态：机械腿已记录（2026-10-04 真跑），模型生成腿未运行。** 与 `tests/red-case.md`
> 配对：同一检查器判定「模板引导下的产物」达标（exit 0），而无引导基线失败（exit 1）。
> 本包自身就是一份按本模板规范产出的完整技能包，因此以它为 GREEN 标定物跑一次机械回归。

## 元信息

```yaml
skill_under_test: "complex-skill (template package itself, as the guided product)"
test_id: "GREEN-001"
test_type: "GREEN"
paired_red: "RED-001"
created: "2026-10-04"
judged_by: "scripts/validate_skill_package.py (bundled, deterministic)"
status: "mechanical leg recorded; model-generation leg not run"
```

## 测试场景

- 输入：与 RED 相同的请求类别（把多步骤、带脚本与参考文档的流程做成可复用技能）。
- 引导条件：**有**——完整按本模板的 Phase 1–3 工作流与 A 组 Definition of Done 产出。
- 判定：同一检查器、同一退出码口径；写出 → 校验 → 修正，直到 exit 0。

## GREEN 判定（真实输出，原样）

命令（在本包根目录执行）：`python3 -B scripts/validate_skill_package.py .`

```
PASS — . satisfies the complex template's Definition of Done
```

退出码：0。

覆盖确认：该次通过同时验证了 RED 的 14 类违约在引导产物中全部消失——frontmatter 三字段、
负向触发、When to Use / When Not to Use、分阶段工作流、Error Handling、Limitations、
references/examples/scripts/tests 的存在性与实际内容（P8–P11）。

## 对照小结

| 维度 | RED（无引导） | GREEN（模板引导） |
|---|---|---|
| 机械判定 | FAIL，14 项违约，exit 1 | PASS，0 违约，exit 0 |
| 产物形态 | 单文件短提示词 | SKILL.md + references×3 + examples×2 + scripts×1 + tests×2 |
| 可复跑校验 | 无 | 包内检查器，退出码即判据 |
| 边界与负例 | 全部缺位 | description 负向边界 + When Not to Use + Error Handling 分支 |

## 替换指引（实例化你自己的技能时）

1. 按 Phase 1–3 产出你的技能包后，在包根跑 `python3 -B scripts/validate_skill_package.py .`，
   把输出与退出码原样替换进本节。
2. 同一请求的 RED 腿见 `tests/red-case.md`；两腿唯一变量必须是「是否加载本模板」。
3. GREEN 通过不等于可发布：业务正确性仍需按实例的 Runtime Task DoD（SKILL.md 的 B 组）
   做边界与压力测试。
4. 不要填写推测内容——没跑就写「未运行」。
