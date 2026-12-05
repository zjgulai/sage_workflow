# 7709037530175426323

- 二级 skill：推荐搜索算法运营工作流
- 三级 skill：配置推荐策略参数
- 场景：棉朵BloomBaby 年货节大促实时调价联动——5 个推荐场景（首页猜你喜欢/搜索结果页/商详页关联推荐/大促会场页/Push召回）的价格敏感特征权重（折扣力度/价格带匹配/促销标签信号）倾斜 + 促销标签提权参数配置，基准日 2026-01-05、大促窗口 2026-01-07~01-20
- 模板来源：参考题 7705056892300791567（双11五场景11参数）；差异化=年货节档期、13参数（八项特征权重含价格敏感特征组 w_disc/w_pband/w_ptag + promo_boost/discount_floor/price_window/boost_cap）、CFG-07 为提权联动（boost↑→floor 不升且 cap 不降）、事实依据新增价格带弹性与三次大促标签复盘
- 状态：答案包已生成（2026-11-28），待领题/豆包实验
- 附件：5 份；交付物：1 份
- 产物：answer.json(94行) / tmp/spec.json / tmp/gen_data.py / tmp/stats.json / tmp/rubrics_fill.json / tmp/form_extra.json / tmp/fill_task.js / tmp/upload_files.js

## 关键数字（stats.json 自洽）

- 参数面：5 场景×13 参数=65 项；6 条指令（I-01 promo_boost / I-02 discount_floor / I-03 boost_cap / I-04 price_window / I-05 权重倾斜 / I-06 recall_size）全量执行
- 审批：需审批 19 项（promo_boost×5 +30%~+60%、discount_floor×5 -25%~-50%、boost_cap×2 首页+25%/会场+37.5%、price_window×5 -50%、recall_size×2 +60%/+50%）；常规 43 项（权重 40 项+boost_cap×3 +12.5%）；不变 3 项
- 权重归一化（CFG-03）：首页 ptag+0.04→0.0800、搜索 disc+0.04→0.1100、商详 disc+0.04→0.1000、会场 ptag+0.06→0.1200、Push disc+0.04→0.1100；5 场景权重和均=1.0000
- 联动校验（CFG-07）：promo_boost 上调的 5 场景 discount_floor 均下调且 boost_cap 均上调，全部通过
- 能力选择：[6/6]（参考包旧格式为 [5/6]，按 wave07 约定 options 取原文 6 项、pick 全选；平台或存第 6 项未勾选情形，领题时按实际选项核对 ability_pick）
