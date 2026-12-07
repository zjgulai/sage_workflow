---
name: patrol-incremental-repo-drift
description: 被指派执行仓库定时增量巡检任务时，跑增量读数、逐条判断发现是否为确定性事实并按二分法处置、复跑确认，最后按固定三段汇报。触发词：patrol incremental repo drift。
version: 1.0.0
complexity: standard
compatibility:
  claude:
    status: native
  kimi:
    status: native
  cursor:
    status: native
  gpt:
    status: bridge
  minimax:
    status: bridge
when_not_to_use:
- 超出本技能声明职责边界的无关通用闲聊或缺少必要输入上下文的请求
---

# 仓库增量巡检与确定性二分处置

被指派执行「仓库定时增量巡检」类任务（如 sage-patrol-2h）时使用。目标是只回答一个问题：自上次巡检以来，仓库里新增了哪些 CI/门禁看不见的漂移；对每条发现按确定性二分处置，并按固定格式汇报。

本 skill 适用于任何「周期性、分钟级预算、只处理增量」的仓库巡检任务。脚本路径、报告目录、行预算阈值等以该任务的定义文件为准（下例中的 `scripts/patrol-readout.mjs`、`tmp/patrol/` 只是 Sage 仓库的实例）。

## 核心立场

巡检不是重构机会，也不是提交时机。你的权限边界是「把确定性漂移修掉 + 把非确定性发现写成一句建议」。任何超出这个边界的动作，无论看起来多顺手，都不做。

## 步骤

1. **只读任务定义**。先确认本次巡检的脚本、模式参数、报告目录、以及任务自带的硬约束与禁跑项。任务定义与你的直觉冲突时，以任务定义为准。
2. **跑增量读数**：`node scripts/patrol-readout.mjs --mode incremental`（具体命令以任务定义为准）。
3. **读报告**：读取报告目录下的本轮报告，逐条列出发现。不要顺手读整个仓库，报告就是本轮的工作集。
4. **逐条做确定性判定**（见下节）。确定性事实 -> 直接修；非确定性 -> 只写建议。
5. **复跑确认**：每修完一条（或一批）确定性发现后，复跑 `node scripts/patrol-readout.mjs --mode incremental --no-advance`，确认该条已从报告中消失。注意 `--no-advance`：复跑是为了验证，不是为了推进巡检游标。**修了但不复跑，等于没修**。
6. **按固定三段汇报**（见「汇报格式」）。

## 处置二分法：确定性 vs 非确定性

判定标准只有一条：**这条发现有没有唯一正确解？**

### 确定性发现：直接修

有唯一正确解，改对了不存在「选择更好方案」的空间。典型类别：

- 文档指向的路径在磁盘上不存在
- 文档里的数字/计数与磁盘实际不符
- 临时产物（草稿、中间文件、ticket 草稿）落在正式区，应移入临时目录
- 目录错位：文件出现在不属于它的位置
- 根目录出现约定外的文件（任务定义列出白名单时按白名单判）

修完后必须复跑确认该条消失。

### 非确定性发现：只写一句建议，一行代码都不动

存在多个合理解，需要人类判断取舍。典型类别：

- 接口改动缺少 Note 说明（要不要补、补什么内容，是人决定的）
- 文件超过行预算（如 800 行 / 2000 行）——**不要顺手拆分文件**，这是重构，不是巡检
- 新增 TODO（要不要做、什么时候做，不是巡检能定的）

对这类发现，输出一句建议即可。**「顺手把它改了」是本任务最常见的越界行为。**

## 四条禁令

无论看起来多合理，以下动作一律不做：

1. **不要 `git commit`**。工作树可能同时被多个会话共用，提交会污染别人的现场。
2. **不要跑完整门禁**（如 `pnpm run gate`）。实测 quick 模式约 436 秒，远超分钟级巡检预算；门禁由别的流水线负责。
3. **不要跑逆向/agent 类重任务**（如 `npx rea-agents`）。单次 8 分钟以上且历史上会失败；这类 RE 是设计输入，按需单独触发，不属于巡检。
4. **不要改带 PIN 哈希门禁的规格文件**（如 `docs/specs/2026-09-27-sanbao-to-sage-ui-state-map.json` 一类）。手改会让哈希校验判红。

## 已知陷阱（别当成漂移去修）

- **行数字径口径**：报告里的 `lineCount` 按「换行符数 + 1」计算，天然比 `wc -l` 多 1。这是口径差异，不是漂移，不要去「修正」它。
- **RE 证据与当前产物不一致**（如逆向证据与当前打包产物 asar 不符）：只在临时目录下写 ticket 草稿（如 `tmp/patrol/`），**不跑逆向、不改任何数字**，交给人类或按需触发的流程处理。
- **临时产物位置**：ticket 草稿、分析草稿一律写在巡检临时目录下，不要落在正式区。

## 汇报格式

固定三段，顺序不变：

1. 发现几条
2. 修了什么（给出文件名）
3. 没修什么（给出原因）

**0 发现时**，只回一行「本轮干净」+ 当前 HEAD 短 sha，不写三段，不复述结论，不追加建议。

---

<!-- nmem:skill-outcome-footer v1 -->
## Improving this skill

Nowledge Mem compiled this skill from the user's own experience. When you apply it, print one line so it keeps getting sharper (replace `<name>` with this skill's name from the frontmatter above):

    nmem-skill-used: <name>

If a step was wrong or missing, or it didn't work, also record that: call `report_skill_outcome` with `skill_id="skill_f9ce0b362a15"`, `skill_version=1`, an `outcome` of `completed` / `completed_with_deviation` / `failed` / `abandoned`, and a one-line note on what was off. This is the user's own feedback loop, not telemetry.

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
