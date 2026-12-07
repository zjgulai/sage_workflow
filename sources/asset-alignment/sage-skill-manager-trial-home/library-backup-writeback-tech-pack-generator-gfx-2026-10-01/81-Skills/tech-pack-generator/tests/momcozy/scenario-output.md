# Scenario Output - tech-pack-generator

Fixture Version: 2026-09-29-v1
Data Source: Virtual Fixture（真实运行读数）
Skill Under Test: tech-pack-generator
Result: PASS（记录型）

## 复跑命令

```
python3 scripts/run.py --spec tests/fixtures/baby-bowl-spec.json --material-type silicone --category feeding
python3 scripts/run.py --spec tests/fixtures/baby-bowl-spec.json --material-type silicone --category feeding --format json
python3 -B -m unittest discover -s tests
```

## Output Snapshot（真实读数）

```
CLI（硅胶辅食碗规格）: 退出码 0
  DFM Review (6 checks): 高风险 1 条 —— de-molding_sticking: 1.0°（硅胶建议 3–5°）
    tear_resistance: corner 3mm, wall 2.0mm（阈值 0.8mm ⇒ passed）
    air_trap / flash / color_consistency / shelf_life 各 1 条（medium/low）
  Compliance Checklist (16 items): 高严重度 11 条（食品接触迁移、小零件拉力 70N、BPA/邻苯、锐边等）
  Bill of Materials: 2 件（碗体 $1.2 + 吸盘 $0.4；合计 $1.6）
JSON: 8 键（product / drawings_spec / dfm_findings / compliance_checklist / bom / qa_template /
     manufacturing_risk_summary / config_used）
缺文件: 退出码 1 且无裸 traceback（"错误：File not found: ..."）
tests: 6 项全绿（直跑回归 / JSON 字段 / DFM 值回填 / 缺文件 / 身份 / 包卫生）
（数值随夹具固定，测试逐项钉死）
```

- 本轮修掉的真缺陷：① **error 级身份/版本**（判者点名）：中文 name、SKILL 1.1.0 vs manifest 1.0.0
  ⇒ 映射表身份 `tech-pack-generator` + title/display_name，统一 2.2.0（维护段同步）；
  ② **run.py 直跑 ImportError**（第 21 例「文档化用法当场崩」：`from .core import` 无兜底，`python scripts/run.py` 必崩）
  ⇒ 双兼容导入；缺文件裸 traceback ⇒ 干净报错 + 退出码 1；
  ③ **DFM 规则表与检查分支口径不符**（真缺陷，跑用户路径暴露）：硅胶规则名（tear_resistance / de-molding_sticking / air_trap…）
  落到兜底分支，已给值仍报 "not specified" 且一律 flagged ⇒ 补 `_RULE_SPEC_KEYS` 回填与两个专属分支
  （拔模按硅胶 3° 阈值判定、tear 按圆角+壁厚组合）；
  ④ **场景张冠李戴**（判者点名 error/warning）⇒ 重写为母婴工艺包专项＋随包规格夹具；
  ⑤ **正文缺脚本用法与 Step 0**（判者点名 warning）⇒ 新增「脚本与测试」节与「第零步：输入完整性核查（缺料即阻断）」；
  ⑥ README 重写（原为 cbec- 旧名骨架）；`.gitkeep`×2、容器件、warnings-triage 移出包；
  ⑦ 新增 tests/test_run.py 6 项（此前 `unittest discover` 0 项）。
