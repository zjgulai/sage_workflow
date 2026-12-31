# Business Context（私有上下文 — 团队内部）

> 本文件含品牌私有信息，按 repo-layout「私有上下文解耦原则」从 SKILL.md 拆出。通用方法论在 SKILL.md 与 pitfalls.md；本文件只放业务事实。

## 品牌宇宙

- 唯一品牌：**棉朵BloomBaby / 棉朵（上海）母婴科技有限公司**
- 品牌禁词（产物中零容忍，含 xlsx XML 内部）：`朵芽`、`Dooya`、`dooya`、`乐购优品`

## 项目结构事实

- 顶层目录：`source/ answers/ docs/ batches/ scripts/ tmp/`
- `answers/<tid>/` 内部固定：`TASK.md / answer.json / attachments/ / deliverables/ / doubao_output/ / simulation/ / attempt_input/ / tmp/`，不新增平行目录
- `answers/_shared/` 是跨题唯一共享文档家（BRAND_BIBLE / TASK_QUALITY_GATE / SIMULATION_PLAN / SUBMISSION_SOP / DOUBAO_IO / data）
- `docs/tasks/<tid>.md` 每题档案；`docs/tasks/README.md` 总索引（只由 closeout 维护）
- `tmp/` 一次性产物区；豆包实验材料放 `tmp/doubao_prompt_pack_<日期><序号>/`
- `simulation/` 与 `doubao_output/` 严格分离

## 提交 SOP

- 权威文档：`answers/_shared/SUBMISSION_SOP.md`
- 表单在 Garfish shadowRoot（找含「评分标准」的 shadow host），不是 light DOM
- 附件上传走 localhost:18923 静态服务（需 CORS + Private-Network 头）
- 「回答反馈链接」必填；填完先「暂存」验证时间戳再「提交」
- 提交后必须重开 mark 页见「已完成全部题目」才算成功

## 敏感信息

- 专家联系方式手机号（`feishu` 字段）出现在私仓 `tmp/` 与 `answers/<tid>/tmp/` 表单注入脚本中；源仓为 Private，仍避免向公开渠道粘贴 tmp 脚本
- **公仓快照脱敏铁律**：同步 `xpert/` 至公开仓库（如 `sage_workflow/xpert/`）时，必须将 `answers/*/tmp/{form_extra.json,spec.json}`、`gen_data.py` 与 `fill_*.js` 中所有 `feishu` 11 位手机号置空为 `""`，剔除顶层 `tmp/`、`.devin/` 与本机绝对路径，并做零凭证/零敏感文件名扫描
- 豆包/飞书链接为会话产物，仅存于答案数据中
- 会话 cookie/凭证禁止入库（`.gitignore` 已含 `tmp/xpert_cookies.json`、`*cookies*.json`）
