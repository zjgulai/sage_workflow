---
title: Xpert 题目协作提交 SOP（ego lite + 豆包工作）
doc_type: workflow
module: xpert
 topic: task-submission
status: stable
created: 2026-11-16
updated: 2026-11-16
owner: self
source: human+ai
---

# Xpert 题目协作提交 SOP

适用场景：在 ego lite 浏览器中已打开 Xpert mark 页面，用户在本地运行豆包工作.app 完成真实实验，AI 辅助填写表单、提取结果、提交。

已验证案例：`7705056856569696040`（客服知识版本发布）、`7705056788165414696`（产品验收标准），均提交成功。

## 0. 环境清单

| 组件 | 要求 | 说明 |
|---|---|---|
| ego lite 浏览器 | 已登录 corexpertdata.com | 表单页通过 `execute javascript` 注入操作 |
| 豆包工作.app | 模型=豆包2.1pro、推理强度=高 | 用户手动运行实验 |
| agent-desktop | 可用 | 读取豆包工作窗口（AX 窗口，标题随任务变化） |
| 本地 HTTP server | `localhost:18923`，CORS 头必备 | 服务答案包目录供文件上传 fetch |

server 必备响应头：`Access-Control-Allow-Origin: *`、`Access-Control-Allow-Private-Network: true`、`Access-Control-Allow-Headers: *`、`Access-Control-Allow-Methods: GET,HEAD,OPTIONS`。脚本参考 `/tmp/xpert_files/server.py`，每次做题前确认 root 指向当前题答案包目录且 `curl` 返回 200。

## 1. 阶段一：表单填写（ego lite）

### DOM 结构（关键）

- 表单字段在 **shadow DOM**：定位方式 = 遍历 `document.querySelectorAll('div')`，找 `shadowRoot.textContent` 含「评分标准」的 div。
- 「暂存 / 提交 / 重置」按钮在**主文档**，不在 shadow root。
- 文本字段可用 `data-field-id` 精确定位（如 `expert-mode-output-feedback-link-textarea`）。

### 填写方法

```js
// textarea/input 通用写入（React controlled 兼容）
var setter = Object.getOwnPropertyDescriptor(
  el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype,
  'value').set;
setter.call(el, value);
el.dispatchEvent(new Event('input', {bubbles:true, composed:true}));
el.dispatchEvent(new Event('change', {bubbles:true, composed:true}));
el.dispatchEvent(new Event('blur', {bubbles:true, composed:true}));
```

- 字段识别：向上遍历父级找 label 文本（<60 字），或直接用 `data-field-id`。
- radio：`input[type=radio][name=...]` 按 value 匹配后 `.click()`；name 每题不同（rc_unique_N），按选项语义定位。
- checkbox：同理 `.click()`，验证 `checked=true`。
- 按钮：主文档 `document.querySelectorAll('button')` 按 textContent 精确匹配。

### 文件上传（input[type=file]）

```js
var r = await fetch('http://localhost:18923/<urlencoded-path>');
var b = await r.blob();
var f = new File([b], filename, {type: mime});
var dt = new DataTransfer(); dt.items.add(f);
input.files = dt.files;
input.dispatchEvent(new Event('change', {bubbles:true, composed:true}));
input.dispatchEvent(new Event('input', {bubbles:true, composed:true}));
```

- 表单内有多个 file input，按 DOM 顺序对应：提示词附件 → 理想回复附件 → 豆包输出附件（做题时先枚举确认 index）。
- 验证方式：附件区出现「文件名 + KB 大小」芯片。

### Rubrics

- 每条评分标准含 7 个字段（核心判分点/达标标准/专业判断说明/依据来源/数值与容差/合理替代边界/Gate候选）。
- 逐条展开卡片填写，完成后列表显示「已完成」。
- 数量以题目要求为准（本项目惯例 10 条）。

### 暂存验证（不可跳过）

点「暂存」后必须确认：`暂存时间：MM-DD HH:MM:SS` 更新 + 出现「暂存成功」。**DOM 有值 ≠ 已保存**，以时间戳为准。

## 2. 阶段二：豆包实验

### 用户侧操作（给用户的材料）

- 提示词文件：`/tmp/xpert_files/PROMPT_<主题>_实验提示词.txt`
- 附件：`answers/<tid>/attachments/` 下全部 xlsx
- 操作指引：`/tmp/xpert_files/豆包实验操作指引.md`
- 要求：模型=豆包2.1pro、推理强度=高

### AI 侧监控与提取（agent-desktop）

- 豆包工作主窗口有 AX 暴露（`agent-desktop list-windows` 找 app=豆包工作）；内嵌云浏览器窗口**无 AX**，只能截图+坐标。
- 完成信号：`共用时 X 分 X 秒` + 「完成 N/N」。
- 输出文本：从 AX snapshot 树提取回复全文。
- 下载交付物：AX click 可能报 `occluded by group` → 用 `--debug` snapshot 取按钮 bounds → `mouse-click --xy` 坐标点击 → **等待 30–60s**（飞书导出慢）→ 查 `~/Downloads/` 新文件 → `python zipfile` 验证 sheet 名。注意可能产生 `文件名 (1).xlsx` 重复下载。

### 需要用户手动提供的两项

1. **分享链接**：右键菜单不在 AX 树。让用户在回复上右键→分享/复制链接。可能产出 `doubao.com/thread/...` 或 `feishu.doubao.com/sheets/...`（交付物是飞书表格时），两者都可填。
2. **反馈链接**：**是否必填因题而异**（客服知识题可空，验收标准题必填拦截提交）。让用户找 `doubao.com/thread/...` 类链接；找不到时先尝试提交看校验提示。

## 3. 阶段三：豆包区字段

| 字段 | 填法 |
|---|---|
| 模型版本确认 checkbox | 仅当界面确认「豆包 2.1 Pro 高」+ 任务模式匹配时勾选 |
| 输出文本 | AX 提取的回复全文 |
| 分享链接 | 用户提供 |
| 反馈链接 | 用户提供；无产物时看校验是否必填 |
| 输出附件 | 下载的交付物 xlsx，经 localhost server 上传 |
| 难度 | 按答案包口径（惯例「中」） |
| 评级 | **对照 GT 实质差异评定**：六项要求覆盖度、关键数值判定、是否有数据边界意识。全中→优秀；有遗漏/口径偏差→基本达标 |
| 评价 | 写明对照 GT 的逐项核对结论 + 亮点/差距，150–450 字 |
| 运行时长 | 实测映射选项（少于40min / 40–90min / 90min以上） |

## 4. 阶段四：提交与验证

### 提交前硬规则

1. 填完豆包区后**必须先点「暂存」并确认时间戳更新**，再点「提交」。
2. 若提交报「请填写 XX」：该字段 React state 未注册（DOM 有值但框架未收）。处理顺序：
   a. 再点一次「暂存」，等 30–60s 自动保存防抖捕获；
   b. 仍不行 → `location.reload()` 刷新（草稿在服务端不丢）→ 确认字段回填 → 直接提交。
3. 若按钮变 `disabled` + 页面卡 loading/spinner：提交状态机卡死，**刷新页面即可恢复**，草稿不丢。

### 成功判定（不要凭 toast）

- 提交成功 = 页面跳转 workbench。
- 权威验证：重新打开 mark URL → 显示 **「已完成全部题目」**。
- 工作台计数：已提交 +1、作答中 -1。

## 5. 坑点速查表

| # | 坑 | 解法 |
|---|---|---|
| P1 | 表单在 shadow DOM，按钮在主文档 | 两处都扫；字段找含「评分标准」的 shadowRoot |
| P2 | 文件上传 fetch 被 CORS/PNA 拦截 | localhost server 加 `Access-Control-Allow-Private-Network: true` |
| P3 | `agent-desktop screenshot --output` 参数不存在 | 截图路径是位置参数：`agent-desktop screenshot /tmp/x.png` |
| P4 | 豆包工作云浏览器无 AX | 截图+坐标点击；`delivered_unverified` 必须截图/文件系统二次确认 |
| P5 | 下载按钮被浏览器组遮挡，AX click 失败 | `--debug` snapshot 取 bounds → 坐标点击 → 等飞书导出完成 |
| P6 | 分享/右键菜单不在 AX 树 | 请用户手动操作提供链接 |
| P7 | 反馈链接必填性因题而异 | 提交试一次看校验；提前问用户要 `doubao.com/thread/` 链接 |
| P8 | DOM `.value` 有值但 React state 未注册 | 暂存验证时间戳 → 必要时刷新页面让服务端草稿回填 |
| P9 | 提交失败后按钮 disabled 卡死 | 刷新页面恢复，草稿在服务端 |
| P10 | toast 提示不可信 | 以「已完成全部题目」页面 + 工作台计数为准 |
| P11 | 误判「表单未挂载」：查 `[id*=vibe-coding]` 容器的 light DOM 得 0 divs | 表单在 garfish shadowRoot（`garfish_app_for_vibe-coding__*`），必须 `host.shadowRoot.querySelectorAll`；容器 light DOM 永远为空属正常。判死前先查 shadowHosts |
| P12 | garfish host id 含随机后缀，每次加载不同 | 用 `document.getElementById` 精确匹配不行时，遍历 shadowHost 找 `shadowRoot.textContent` 含「评分标准」的 div |

## 6. 每题执行清单（复制即用）

```
[ ] 1. 答案包就绪：answers/<tid>/{answer.json, attachments/, deliverables/}
[ ] 2. localhost:18923 指向答案包目录，curl 验证 200
[ ] 3. ego lite 打开 mark URL，等表单渲染（含「评分标准」shadowRoot）
[ ] 4. 填身份/能力/提示词/附件/步骤/golden/rubrics/联网项 → 暂存验证
[ ] 5. 给用户实验材料 → 用户跑豆包 2.1 Pro 高
[ ] 6. agent-desktop 监控完成 → 提取输出文本+耗时
[ ] 7. 坐标点击下载 → 验证 xlsx → 存 doubao_output/
[ ] 8. 向用户要分享链接+反馈链接
[ ] 9. 填豆包区全部字段+输出附件 → 暂存验证时间戳
[ ]10. 提交 → 跳转 workbench → 重开 mark 页验证「已完成全部题目」
```
