# 以色列 PSI 个护库存监测看板 / Israel PSI Personal-Care Inventory Monitor

追觅（Dreame）以色列渠道体系下 6 款个护产品的双口径（出货 Sell-in vs 零售动销 Sell-out）库存监测看板。

## 覆盖产品（2026 H1）
| 品类 | SKU |
|---|---|
| Air style | 6976233677392 |
| Air style Pro | 6977328063168 |
| Airstyle pro HI | 6979181922927 |
| Aerostraight | 6978515250613 |
| Hair Pocket | 6976233674315 |
| Hair Removal（Nova IPL） | 6976233674971 |

## 文件说明
- `index.html` / `以色列PSI_june2026-个护库存监测看板.html` — 看板（核心监测表 + 月度动销 SO + 分渠道明细 + 出货 vs 动销对比）
- `以色列PSI_june2026-个护库存监测表.xlsx` — 配套 Excel（核心监测 / 月度动销 SO / 分渠道动销 / 说明）
- `update_pc_monitor.py` — 一键重生成脚本
- `以色列PSI_june2026.xlsx` — 源台账（Cristallino 出货 + M.H / ALM / KSP / 官网 / 直营店 5 渠道动销）

## 本地更新
把新的源台账（同名或改成对应文件名）放到脚本同目录，运行：
```bash
python3 update_pc_monitor.py 以色列PSI_june2026.xlsx
```
会重新生成 `index.html` 与 `以色列PSI_june2026-个护库存监测表.xlsx`。

## 关键口径
- **出货 Sell-in** = 进口商 Cristallino 发货量
- **动销 Sell-out** = 5 条零售渠道零售量
- 两者差额为**通路缺口**（Hair Removal 出货 2,328 台、5 渠道零售仅 23 台，疑流向商超/B2B/出口等未入台账通路，状态标为「通路待核实」）

## 数据来源
以色列渠道台账（2026 年 1–6 月）+ 2026 年以色列双周会会议材料交叉核实。
