# Scenario Input - tech-pack-generator（母婴工艺包专项）

Fixture Version: 2026-09-29-v1（本地夹具，随包分发）
Fixture Path: `tests/fixtures/baby-bowl-spec.json`

## Prompt

`为这款母婴硅胶辅食碗生成面向工厂的 Tech Pack：DFM 审查、母婴合规清单、BOM 与制造风险摘要。`

## Data Slice

- 规格：食品级液态硅胶（LSR）、壁厚 2.0mm、拔模 1.0°、圆角 3mm、含倒扣、外观面＝刻度线凹刻纹理；零件 2 件（碗体/吸盘）
- 预设结论：DFM 6 条（高风险 1＝脱模粘连，拔模 1.0° < 硅胶建议 3–5°）；合规 16 条（高 11）；
  BOM 2 件合计 $1.6；制造风险摘要指向脱模与圆角/壁厚组合
