# 主提示词（分阶段执行）

## Phase 1 · 矩阵规划
```
目标：{公司/赛道/人物}
深度等级：{L1/L2/L3/L4}

请先输出一个 3×4 查询矩阵（中/英/本地语言 × 画像/财务/竞争/风险），
并标注每条查询预期命中哪一 Tier 来源。
暂不执行搜索。
```

## Phase 2 · 分层检索
```
现在按矩阵并行执行搜索，分 L-广度/L-权威/L-时效 三层。
合并去重后输出 URL 列表，每条打 Tier 标签，按 Tier 升序排列。
不要抓取正文。
```

## Phase 3 · 深读与字段
```
对 Tier 1–2 全部 URL 抓取正文，Tier 3 只抽相关段落。
按 references/field-schema.md 填充字段，每字段附
source_url / source_tier / extracted_quote / confidence。
缺失留空，禁止编造。
```

## Phase 4 · 分析与洞察
```
选用 {框架列表}，对提取结果做分析。
生成 ≥{N} 条"事实→推理→结论→影响"四段式洞察。
```

## Phase 5 · 自审与输出
```
执行 critique-prompt.md 自审，通过后按 OUTPUT_FORMAT.md 五段式输出。
```
