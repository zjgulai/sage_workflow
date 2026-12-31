# xpert 项目协作规则

本项目是 Xpert 标注任务的答案资产库（数据项目，非代码项目）。全局规则见 `~/.claude/CLAUDE.md`，此处只记项目特有事实。

## 结构约定

- `answers/<tid>/` 内部结构固定：`TASK.md / answer.json / attachments/ / deliverables/ / doubao_output/ / simulation/ / attempt_input/ / tmp/`，不新增平行目录。
- `answers/_shared/` 是跨题唯一共享文档家（BRAND_BIBLE / TASK_QUALITY_GATE / DOUBAO_IO / SIMULATION_PLAN / SUBMISSION_SOP / data）。
- `docs/tasks/<tid>.md` 是每题档案；`docs/tasks/README.md` 是总索引，状态变更时同步更新。
- `tmp/` 是一次性产物区，允许提交 git 但不视为正式资产。
- 豆包实验材料（PROMPT_*.txt + 操作指引 md）一律放项目内 `tmp/doubao_prompt_pack_<日期><序号>/`，不再写 /tmp。
- 顶层目录：`source/ answers/ docs/ batches/ scripts/ tmp/`。

## 提交 Xpert 题目的 SOP

权威文档：`answers/_shared/TASK_QUALITY_GATE.md`（前置质量门禁）+ `answers/_shared/SUBMISSION_SOP.md`（提交操作）。关键坑位：

- 表单在 Garfish shadowRoot（找含「评分标准」的 shadow host），不是 light DOM。
- 附件上传走 localhost:18923 静态服务（需 CORS + Private-Network 头）。
- 「回答反馈链接」必填；填完先「暂存」验证时间戳再「提交」。
- 提交后必须重开 mark 页见「已完成全部题目」才算成功。
- 输入附件不得泄漏逐行结论、答案行示例或完整成品模型；GT/输出/模拟文件禁止混入提示词附件。
- 模拟产物只能留 `simulation/` 做压力测试，禁止写入 answer.json 豆包区或平台表单。
- 模拟输出与豆包实测输出严格分离（`simulation/` vs `doubao_output/`）。

## 敏感信息

- 专家联系方式手机号出现在 `tmp/` 注入脚本中；仓库为 Private，仍避免向公开渠道粘贴 tmp 脚本。
- 豆包/飞书链接为会话产物，仅存于答案数据中。
