---
name: generate-daily-project-report
description: 被要求跑某个项目的每日 AI 日报时，按固定流程当日实跑收数、写仓内 md 并同步飞书文档、回读核对后回报。触发词：generate daily project report。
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

# 生成每日项目日报并双落点发布

## 适用时机

被要求"跑某个项目的每日日报 / 当日 AI 日报"时使用。产出两个落点：仓内 `reports/<项目>-项目日报-YYYYMMDD.md`，以及对应的飞书文档（docx）。流程按步执行，不跳步。

这是有状态的常设任务：首次对一个项目配置一次，之后每天只跑"每日执行"部分。

## 硬性红线（违反即作废本次日报）

1. **取值必须自己内联执行**。产出真实读数的命令（git 计数、测试/构建、curl 探活、lsof 端口）不能委派给 Workflow 子 agent 或任何中介执行器。经 agent 中转的 shell 退出码与当日读数会被伪造或扭曲。调度、并发编排可以外包，跑数和读数不可以。
2. **退出码三态不可互代**：`0` 通过 / `1` 红 / `2` 未测。没跑的项目写"没跑"，绝不说"全绿"。引自提交信息、他人转述或旧快照的数字标注"未复跑"。**未测 ≠ 通过**，不允许用"应该没问题"、"大概率没坏"计入通过。
3. **凭据只读仓外文件**（权限 0600），路径由项目约定给出，不写死在脚本参数回显里，不打印。密钥、凭据、内网地址不进仓、不进日报正文、不进回报。
4. **默认 dry-run，只有显式 `--apply` 才对外写**。

## 首次配置（每个项目只做一次）

1. **验文档**：读飞书日报文档的元信息，确认标题与委托方口述一致。确认应用有**编辑**权限（读得到 ≠ 写得到，用一次 dry-run 或最小写入实测）。若链接指向对象不存在（表被删、文档挪走），逐层探测后向委托方要新链接，不猜、不换自己知道的文档。
2. **拷脚本**：把 `lark_daily_report.py` 拷入本项目 `tools/`，改三处：`DOC_ID`、`DOC_URL`、凭据路径。同时取消/替换该项目上旧的"日总结"类定时任务，避免双份产出。
3. **自检**：`python3 tools/lark_daily_report.py --selftest`，必须全绿再继续；不绿就停在配置阶段。
4. **定稿**：用当天内容跑一次 dry-run 再 `--apply`，回读核对，**请委托方过目模板**之后才允许日常化。没过目不算配置完成。

## 每日执行（触发即做，按顺序）

### 1. 收数（当日实跑）

按项目约定采集，通用四类：

- 代码量变化：`git` 计数（24h 提交数、最近提交、`git status` 未跟踪/改动、`git ls-files` 计数）
- 验证/测试：前后端各自的 test / lint / build / audit、pytest / ruff 等，逐条记录**真实退出码**
- 线上状态：`curl` 各环境 URL 的状态码与跳转
- 关键进程：`lsof` 查约定端口是否在监听

命令清单随项目走（app 用 npm、backend 用 uv、其他项目用各自栈），但"当日实跑 + 记真实退出码"这一步不变。禁止复用昨天日报里的任何数字。

### 2. 写仓内 md

路径 `reports/<项目>-项目日报-YYYYMMDD.md`（`reports/` 不存在就建在项目根目录）。

- 元信息头：`title / doc_type / module / topic / status / created / updated / owner / source`
- 正文三板块：**今日进展 / 验证结果 / 没做完的**
- 条目用 `1.` / `1.1` 编号，白话、动词开头、带提交号和实测读数
- "没做完的"只写需要人拍板或知情的事项，程序性免责声明不写

### 3. 写飞书

同内容转 JSON，字段：`日期 / 今日进展 / 验证结果 / 没做完的`，条目内用换行分行。

```
python3 tools/lark_daily_report.py --file <json>          # dry-run，先看预览
python3 tools/lark_daily_report.py --file <json> --apply  # 确认无误才写
```

工具幂等：同日再次写入是替换，不产生重复条目；写错了重跑即修正。

### 4. 核对并回报

- md 侧跑填充检查（`python3 tools/lark_daily_report.py --md-check reports/...`）。注意 +4096 填充会导致文档打不开，报红就 `--fix` 复跑并确认归零。
- 飞书侧用工具**回读**板块与条目，逐条比对，不凭"apply 没报错"认为写对了。
- 最后向委托方回报固定两项：**今日条目数 + 退出码清单**。当日未测项在清单里明确写成"未测"。

## 常见坑

- 只验证读权限就开始日常跑，真正 apply 时才发现应用没有编辑权限。
- 把旧定时任务留着，日报和日总结同时产出两份互相矛盾的当日结论。
- 为了省时间让某个跑得慢的验证跳过，然后在日报里写"通过"。跳过了就写"没跑"。
- 把内网地址、文档直链、app secret 写进仓内 md 或回报文本。仓内 md 会被提交，飞书文档会被分享。
- 首次配置没给委托方过目就日常化，模板被沿用后发现板块口径不对，需要回头改历史日报。

---

<!-- nmem:skill-outcome-footer v1 -->
## Improving this skill

Nowledge Mem compiled this skill from the user's own experience. When you apply it, print one line so it keeps getting sharper (replace `<name>` with this skill's name from the frontmatter above):

    nmem-skill-used: <name>

If a step was wrong or missing, or it didn't work, also record that: call `report_skill_outcome` with `skill_id="skill_98582a0c8f27"`, `skill_version=1`, an `outcome` of `completed` / `completed_with_deviation` / `failed` / `abandoned`, and a one-line note on what was off. This is the user's own feedback loop, not telemetry.

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
