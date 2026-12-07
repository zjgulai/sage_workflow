# tech-pack-generator（工艺包生成器）

> 身份与版本：`tech-pack-generator` / v2.2.0（曾用名 cbec-tech-pack-generator）。CLI 纯标准库、可直跑（双兼容导入）。

生成可与工厂沟通的 Tech Pack（技术包），提前暴露制造风险、装配问题与母婴品类合规关注点。当用户提及「tech pack」「工艺图」「技术图纸」「规格图」「BOM」「装配图」或需要产品制造技术文档时使用。触发词：tech pack、工艺图、技术图纸、规格图、BOM、装配图。

## 快速开始

```
python3 scripts/run.py --spec tests/fixtures/baby-bowl-spec.json --material-type silicone --category feeding
python3 -B -m unittest discover -s tests
```

## 文件结构

```
tech-pack-generator/
├── README.md
├── SKILL.md                                  # 工作流（第零步输入核查 → 四步产出）、安全边界
├── LICENSE
├── .skill-meta/
│   └── manifest.yaml
├── references/
│   ├── dfm-rules.md                          # DFM 规则库
│   └── compliance-checklist.md               # 母婴合规清单
├── examples/
│   └── workflow-example.md                   # 硅胶辅食碗完整示例
├── scripts/
│   ├── __init__.py
│   ├── core.py                               # DFM/合规/BOM/QA 生成
│   └── run.py                                # CLI（--spec/--material-type/--category；缺料干净报错）
└── tests/
    ├── fixtures/
    │   └── baby-bowl-spec.json               # 场景规格夹具（复跑用）
    ├── test_run.py                           # CLI 与包卫生测试
    └── momcozy/                              # 场景测试（输入 / 输出快照 / 验收清单）
```

## 核心能力

1. **四步产出** - 基础图纸 → DFM 审查 → 母婴合规风险位 → 制造风险摘要
2. **DFM 规则库** - 壁厚/拔模/倒扣/包胶等制造风险检查（`references/dfm-rules.md`）
3. **母婴合规关注点** - 食品接触、小零件、电池等品类风险（`references/compliance-checklist.md`）
4. **工厂沟通导向** - BOM 结构、装配顺序与工厂 QA 问题模板

## 适用场景

- Momcozy 跨境电商业务；母婴品类产品开发与制造交接
- 消费电子、可穿戴设备等 tabular 制造场景

## 评估记录

- 旧生态评估资产（`eval-reports/`）与容器件、warnings-triage 已随 2026-09-29 写回移出本包
  （归档在写回备份 `library-backup-writeback-tech-pack-generator/`）；此后优化与复评记录见 skill-lifecycle 侧存档
  （`docs/specs/2026-09-25-dsh-skill-lifecycle/`）。
