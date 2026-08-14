#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
以色列 PSI 个护库存监测 — 数据提取 + 看板/表格生成
用法:  python3 update_pc_monitor.py <源台账.xlsx>

数据源: 以色列渠道台账
  - CRISTALINO : 进口商出货(Sell-in) 与 进口商库存 (cols: SKU,B, JanSales,JanStock,FebSales,FebStock,...)
  - M.H / ALM / KSP / DREAME ONLINE / DREAME STORES : 5 条零售渠道动销(Sell-out)
    * ALM 多一列 December, 故 Jan..Jun 位于 cols 3..8
    * DREAME STORES 为 5 门店 × 6 月块状布局, 月块起始列 [2,7,12,17,22,27]

输出:
  - <同名>-个护库存监测看板.html  (表格优先、专业克制)
  - <同名>-个护库存监测表.xlsx    (核心监测 + 月度动销 + 说明)
"""
import sys, json, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SRC = sys.argv[1] if len(sys.argv) > 1 else '以色列PSI_june2026.xlsx'

# 6 款个护 SKU -> 品类名
PC = {
    '6976233677392': 'Air style',
    '6977328063168': 'Air style Pro',
    '6979181922927': 'Airstyle pro HI',
    '6978515250613': 'Aerostraight',
    '6976233674315': 'Hair Pocket',
    '6976233674971': 'Hair Removal',
}
ORDER = ['6976233677392','6977328063168','6979181922927','6978515250613','6976233674315','6976233674971']
MONTHS = ['1月','2月','3月','4月','5月','6月']

def num(x):
    if x is None: return 0
    if isinstance(x,(int,float)): return x
    return 0

def col(ws):
    return list(ws.iter_rows(values_only=True))

# ---- 1. 出货 / 进口商库存 (CRISTALINO) ----
sellin, stock = {}, {}
wb0 = openpyxl.load_workbook(SRC, data_only=True)
ws = wb0['CRISTALINO']
for row in ws.iter_rows(min_row=2, values_only=True):
    sku = str(row[0]).strip() if row[0] else ''
    if sku in PC:
        sellin[sku] = [num(row[i]) for i in range(2,14,2)]   # Jan..Jun Sales
        stock[sku]  = [num(row[i]) for i in range(3,14,2)]   # Jan..Jun Stock

# ---- 2. 零售动销 (5 渠道) ----
def simple(sheet, cols):
    out = {s:[0]*6 for s in PC}
    if sheet not in wb0.sheetnames: return out
    for row in wb0[sheet].iter_rows(min_row=2, values_only=True):
        sku = str(row[0]).strip() if row[0] else ''
        if sku in PC:
            out[sku] = [num(row[i]) for i in cols]
    return out

mh   = simple('M.H',        range(2,8))                       # Jan..Jun at 2..7
alm  = simple('ALM',        range(3,9))                       # Dec at 2, Jan..Jun at 3..8
ksp  = simple('KSP',        range(2,8))
onl  = simple('DREAME ONLINE', range(2,8))

st = {s:[0]*6 for s in PC}
if 'DREAME STORES' in wb0.sheetnames:
    starts = [2,7,12,17,22,27]   # 5 门店/月 块起始列
    for row in wb0['DREAME STORES'].iter_rows(min_row=3, values_only=True):
        sku = str(row[0]).strip() if row[0] else ''
        if sku in PC:
            for mi,s0 in enumerate(starts):
                st[sku][mi] = sum(num(v) for v in row[s0:s0+5])

# 零售动销 SO = 5 渠道求和
so = {}
for s in PC:
    so[s] = [mh[s][i]+alm[s][i]+ksp[s][i]+onl[s][i]+st[s][i] for i in range(6)]

# ---- 2b. 分渠道 H1 动销 ----
CHANNELS = ['M.H','ALM','KSP','官网','直营店']
CHAN = {'M.H':mh,'ALM':alm,'KSP':ksp,'官网':onl,'直营店':st}
chan_h1 = {s:[sum(CHAN[ch][s]) for ch in CHANNELS] for s in PC}   # 每品类各渠道 H1
chan_tot = [sum(chan_h1[s][i] for s in PC) for i in range(len(CHANNELS))]  # 每渠道 H1 合计
CHAN_COLOR = {'M.H':'#3b82f6','ALM':'#0ea5e9','KSP':'#6366f1','官网':'#64748b','直营店':'#94a3b8'}

# ---- 3. 指标计算 ----
rows = []
for s in ORDER:
    sin_h1   = sum(sellin[s])
    sout_h1  = sum(so[s])
    gap      = sin_h1 - sout_h1
    gap_rate = (gap/sin_h1) if sin_h1 else 0
    jun_stk  = stock[s][5]
    avg_so   = sout_h1/6
    cov      = (jun_stk/avg_so) if avg_so else 0     # 库存覆盖月数(按零售动销)
    ratio    = (sout_h1/sin_h1) if sin_h1 else 0     # 动销率

    # 风险判定（口径偏轻，预留促销去化空间）
    if ratio < 0.05 and sin_h1 >= 500:
        risk, rk, note = '通路待核实', 'verify', '出货远大于零售动销，疑流向商超/B2B/出口等未入台账渠道，需核实真实去向'
    elif cov > 12:
        risk, rk, note = '库存偏高', 'bad', f'进口商库存{jun_stk}台，按当前动销约可卖{cov:.0f}个月，后续促销有望加快去化'
    elif cov > 6:
        risk, rk, note = '库存偏多', 'warn', f'进口商库存{jun_stk}台，按当前动销约可卖{cov:.0f}个月，建议关注动销节奏'
    elif cov < 1.5:
        risk, rk, note = '动销良好', 'good', '动销强、库存偏低，注意补货节奏'
    else:
        risk, rk, note = '正常', 'good', '出货与动销匹配正常'

    rows.append(dict(sku=s, name=PC[s], sin=sellin[s], sout=so[s],
                     sin_h1=sin_h1, sout_h1=sout_h1, gap=gap, gap_rate=gap_rate,
                     jun_stk=jun_stk, cov=cov, ratio=ratio, risk=risk, rk=rk, note=note))

tot_sin  = sum(r['sin_h1'] for r in rows)
tot_sout = sum(r['sout_h1'] for r in rows)
tot_gap  = tot_sin - tot_sout
tot_rate = tot_sout/tot_sin

DATA = dict(rows=rows, months=MONTHS, tot_sin=tot_sin, tot_sout=tot_sout,
            tot_gap=tot_gap, tot_rate=tot_rate,
            channels=CHANNELS, chan_h1=chan_h1, chan_tot=chan_tot,
            gen=datetime.date.today().isoformat())

# =================== HTML (静态, 无 JS) ===================
RISK_CLS = {'good':'r-good','warn':'r-warn','bad':'r-bad','verify':'r-verify'}
RISK_BG  = {'good':'#e6f4ea','warn':'#fef3e2','bad':'#fdecec','verify':'#eef2ff'}
RISK_FG  = {'good':'#137333','warn':'#b45309','bad':'#c0392b','verify':'#4338ca'}

def fmt(n):
    return f'{n:,.0f}'

html = []
html.append("""<!doctype html><html lang="zh"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>以色列 PSI 个护库存监测 2026H1</title>
<style>
* { box-sizing:border-box; }
body { margin:0; background:#eef0f3; color:#1f2329;
  font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif; }
.wrap { max-width:1100px; margin:0 auto; padding:0 0 60px; }
.topbar { background:#1f2937; color:#fff; padding:22px 28px 20px; }
.topbar .t { font-size:19px; font-weight:700; letter-spacing:.3px; }
.topbar .s { font-size:12.5px; color:#cbd5e1; margin-top:6px; line-height:1.7; }
.topbar .s b { color:#fff; font-weight:600; }
.main { padding:24px 24px 0; }
.kpis { display:grid; grid-template-columns:repeat(4,1fr); gap:14px; margin-bottom:26px; }
.kpi { background:#fff; border:1px solid #e5e7eb; border-top:3px solid #2563eb; border-radius:8px; padding:14px 16px; }
.kpi .l { font-size:12px; color:#6b7280; }
.kpi .v { font-size:23px; font-weight:700; margin-top:5px; font-variant-numeric:tabular-nums; }
.kpi .u { font-size:13px; color:#9aa0a6; font-weight:500; }
.sec { background:#fff; border:1px solid #e5e7eb; border-radius:8px; padding:18px 20px 14px; margin-bottom:22px; }
.sec h2 { font-size:15px; margin:0 0 4px; font-weight:700; color:#111827; }
.sec .desc { font-size:12.5px; color:#6b7280; margin:0 0 14px; line-height:1.6; }
table { border-collapse:collapse; width:100%; font-size:13px; }
th,td { padding:9px 11px; border-bottom:1px solid #eee; text-align:right; font-variant-numeric:tabular-nums; }
th { background:#f7f8fa; color:#374151; font-weight:600; font-size:12px; white-space:nowrap; }
td.l, th.l { text-align:left; }
tbody tr:hover { background:#fafbfc; }
tfoot td { font-weight:700; background:#f7f8fa; border-top:2px solid #d1d5db; }
.pill { display:inline-block; padding:2px 9px; border-radius:12px; font-size:12px; font-weight:600; }
.r-good{background:#e6f4ea;color:#137333;} .r-warn{background:#fef3e2;color:#b45309;}
.r-bad{background:#fdecec;color:#c0392b;} .r-verify{background:#eef2ff;color:#4338ca;}
.note { color:#6b7280; font-size:12px; max-width:340px; text-align:left; }
.bar { margin:14px 0 6px; }
.bar .row { display:flex; align-items:center; gap:10px; margin:7px 0; }
.bar .nm { width:128px; font-size:12px; color:#374151; text-align:right; flex:none; }
.bar .track { flex:1; background:#f0f1f3; border-radius:4px; height:18px; position:relative; overflow:hidden; }
.bar .fill { height:100%; border-radius:4px; }
.bar .sin { background:#cbd5e1; }
.bar .sout { background:#2563eb; }
.bar .val { width:78px; font-size:12px; color:#374151; font-variant-numeric:tabular-nums; flex:none; }
.legend { font-size:12px; color:#6b7280; margin:0 0 8px; display:flex; gap:16px; flex-wrap:wrap; align-items:center; }
.legend .sw { display:inline-block; width:11px; height:11px; border-radius:2px; vertical-align:-1px; margin-right:5px; }
.legend b { color:#374151; }
.comp { margin:6px 0 16px; }
.comp .row { display:flex; align-items:center; gap:10px; margin:9px 0; }
.comp .nm { width:128px; font-size:12px; color:#374151; text-align:right; flex:none; }
.comp .track { flex:1; background:#f0f1f3; border-radius:4px; height:20px; position:relative; overflow:hidden; display:flex; }
.comp .seg { height:100%; }
.comp .val { width:74px; font-size:12px; color:#374151; font-variant-numeric:tabular-nums; flex:none; }
.foot { font-size:12px; color:#6b7280; line-height:1.8; background:#fff; border:1px solid #e5e7eb; border-radius:8px; padding:16px 20px; }
.foot b { color:#374151; }
.foot code { background:#f0f1f3; padding:1px 5px; border-radius:4px; font-size:11px; }
</style></head><body><div class="wrap">
<div class="topbar">
  <div class="t">以色列 PSI 个护库存监测（2026 H1）</div>
  <div class="s">数据范围：2026年1–6月</div>
</div>
<div class="main">""")

html.append(f'<p></p>')
# KPI
html.append('<div class="kpis">')
for l,v,u in [('总出货 H1 (台)', fmt(tot_sin),''),('总动销 H1 (台)', fmt(tot_sout),''),
              ('总通路缺口 (台)', fmt(tot_gap),''),('整体动销率', f'{tot_rate*100:.0f}','%')]:
    html.append(f'<div class="kpi"><div class="l">{l}</div><div class="v">{v}<span class="u">{u}</span></div></div>')
html.append('</div>')

# 核心监测表
html.append('<div class="sec"><h2>一、核心监测表</h2><table><thead><tr>')
hdr = ['品类','出货 H1 (台)','动销 H1 (台)','通路缺口 (台)','缺口率','6月末库存 (进口商,台)','库存覆盖月数 (按动销)','风险状态','说明']
for i,h in enumerate(hdr):
    html.append(f'<th class="{"l" if i==0 else ""}">{h}</th>')
html.append('</tr></thead><tbody>')
for r in rows:
    html.append('<tr>')
    html.append(f'<td class="l">{r["name"]}</td>')
    html.append(f'<td>{fmt(r["sin_h1"])}</td>')
    html.append(f'<td>{fmt(r["sout_h1"])}</td>')
    html.append(f'<td>{fmt(r["gap"])}</td>')
    html.append(f'<td>{r["gap_rate"]*100:.0f}%</td>')
    html.append(f'<td>{fmt(r["jun_stk"])}</td>')
    html.append(f'<td>{r["cov"]:.1f}</td>')
    html.append(f'<td><span class="pill {RISK_CLS[r["rk"]]}">{r["risk"]}</span></td>')
    html.append(f'<td class="note">{r["note"]}</td>')
    html.append('</tr>')
html.append('</tbody></table></div>')

# 月度动销 SO 表
html.append('<div class="sec"><h2>二、月度动销 SO（台）— 零售渠道</h2><table><thead><tr>')
mh2 = ['品类'] + MONTHS + ['H1 合计','出货 H1','通路缺口']
for i,h in enumerate(mh2):
    html.append(f'<th class="{"l" if i==0 else ""}">{h}</th>')
html.append('</tr></thead><tbody>')
for r in rows:
    html.append('<tr>')
    html.append(f'<td class="l">{r["name"]}</td>')
    for v in r['sout']:
        html.append(f'<td>{fmt(v)}</td>')
    html.append(f'<td><b>{fmt(r["sout_h1"])}</b></td>')
    html.append(f'<td>{fmt(r["sin_h1"])}</td>')
    html.append(f'<td>{fmt(r["gap"])}</td>')
    html.append('</tr>')
html.append('</tbody></table></div>')

# 分渠道动销明细（by-channel）
CHAN_MAX = [max(chan_h1[s][i] for s in PC) for i in range(len(CHANNELS))]
def heat(v, cmax):
    if not cmax: return ''
    a = 0.07 + 0.45*(v/cmax)
    return f'background:rgba(37,99,235,{a:.3f});'
html.append('<div class="sec"><h2>三、分渠道动销明细（H1，台）</h2>')
html.append('<p class="desc">5 条零售渠道各自的动销贡献。单元格底色深浅 = 该渠道在此品类中的相对量级；「合计」列 = 各渠道之和，与核心监测表「动销 H1」一致。底部一行「渠道合计」为各渠道全品类动销总量。</p>')
html.append('<table><thead><tr><th class="l">品类</th>')
for c in CHANNELS:
    html.append(f'<th>{c}</th>')
html.append('<th>合计</th></tr></thead><tbody>')
for r in rows:
    html.append('<tr>')
    html.append(f'<td class="l">{r["name"]}</td>')
    for i in range(len(CHANNELS)):
        v = chan_h1[r["sku"]][i]
        html.append(f'<td style="{heat(v,CHAN_MAX[i])}">{fmt(v) if v else "—"}</td>')
    html.append(f'<td><b>{fmt(r["sout_h1"])}</b></td>')
    html.append('</tr>')
html.append('</tbody><tfoot><tr><td class="l">渠道合计</td>')
for i in range(len(CHANNELS)):
    html.append(f'<td>{fmt(chan_tot[i])}</td>')
html.append(f'<td>{fmt(tot_sout)}</td></tr></tfoot></table>')

# 各品类渠道构成（堆叠条）
html.append('<p class="desc" style="margin-top:18px;">各品类动销的渠道构成（堆叠条，按渠道占比）：</p>')
html.append('<div class="comp">')
for r in rows:
    parts = []
    tot = r['sout_h1']
    for i,ch in enumerate(CHANNELS):
        v = chan_h1[r['sku']][i]
        if tot and v:
            w = v/tot*100
            parts.append(f'<div class="seg" style="width:{w:.2f}%;background:{CHAN_COLOR[ch]}" title="{ch}: {v}台 ({w:.0f}%)"></div>')
    segs = ''.join(parts) if parts else '<div class="seg" style="width:100%;background:#e5e7eb"></div>'
    html.append('<div class="row">'
                f'<div class="nm">{r["name"]}</div>'
                f'<div class="track">{segs}</div>'
                f'<div class="val">{fmt(tot)}</div></div>')
html.append('</div>')
# 图例
html.append('<div class="legend" style="margin-top:4px;">')
for ch in CHANNELS:
    html.append(f'<span><span class="sw" style="background:{CHAN_COLOR[ch]}"></span>{ch}</span>')
html.append('</div>')
html.append('</div>')

# 出货 vs 动销 对比
html.append('<div class="sec"><h2>四、出货 vs 动销对比（台）</h2>')
html.append('<p class="legend"><b style="background:#cbd5e1;padding:2px 8px;border-radius:3px;">&nbsp;</b> 出货 H1　&nbsp;&nbsp;<b style="background:#2563eb;padding:2px 8px;border-radius:3px;">&nbsp;</b> 动销 H1　|　条形长度按各品类出货量等比缩放</p>')
maxsin = max(r['sin_h1'] for r in rows)
for r in rows:
    ws_pct = (r['sin_h1']/maxsin*100) if maxsin else 0
    wo_pct = (r['sout_h1']/maxsin*100) if maxsin else 0
    html.append('<div class="bar"><div class="row">'
                f'<div class="nm">{r["name"]}</div>'
                f'<div class="track"><div class="fill sin" style="width:{ws_pct:.1f}%"></div></div>'
                f'<div class="val">{fmt(r["sin_h1"])}</div></div>')
    html.append('<div class="row">'
                f'<div class="nm"></div>'
                f'<div class="track"><div class="fill sout" style="width:{wo_pct:.1f}%"></div></div>'
                f'<div class="val">{fmt(r["sout_h1"])}</div></div></div>')
html.append('</div>')

# 说明
html.append('<div class="foot"><b>口径与数据质量说明</b><br>')
html.append('1. <b>双口径</b>：出货(Sell-in) 来自进口商 Cristallino 发货台账；动销(Sell-out) 为 M.H / ALM / KSP / 官网 / 5 家直营店零售合计。两者口径不同，差额（通路缺口）可能流向商超大宗、B2B、出口或清库等未入零售台账的通道。<br>')
html.append('2. <b>库存覆盖月数</b> = 进口商 6 月末库存 ÷ 月均零售动销(H1/6)。本台账仅含<b>进口商库存</b>，无各零售渠道期末库存，该指标用于相对判断，非实际渠道库存周转。<br>')
html.append('3. <b>Hair Removal（脱毛仪）</b>：出货 2,328 台（2月单月 1,442 台为 H1 最大单），但 5 渠道零售仅 24 台，缺口率 99%。周会提及"大宗卖给商超、商超自负盈亏"的先例（X40 UC 1 万台），脱毛仪极可能走同类表外通道。最终定性待核实 Cristallino "Sales" 列是否含商超/B2B 出货。<br>')
html.append('4. <b>数据质量</b>：CRISTALINO 出货含负值（Air style 4月 -25，疑似退货/账务调整），按原值计入；部分月份单元格为空，按 0 计入；Hair Removal 库存 4/5 月为 1、6 月突增至 740，进口商库存登记存在不一致，相关指标仅供参考。<br>')
html.append('5. 本看板由 <code>update_pc_monitor.py</code> 一键生成，每月更新只需替换源台账并重新运行。')
html.append('</div>')

html.append('</div></div></body></html>')

out_html = SRC.rsplit('.',1)[0] + '-个护库存监测看板.html'
open(out_html,'w',encoding='utf-8').write(''.join(html).replace('{gen}', DATA['gen']))
print('HTML ->', out_html)

# =================== Excel ===================
out_xlsx = SRC.rsplit('.',1)[0] + '-个护库存监测表.xlsx'
wb = openpyxl.Workbook()
thin = Side(style='thin', color='D0D5DD')
border = Border(left=thin,right=thin,top=thin,bottom=thin)
hdr_fill = PatternFill('solid', fgColor='F2F4F7')
hdr_font = Font(bold=True, size=11, color='374151')
center = Alignment(horizontal='center', vertical='center')
right = Alignment(horizontal='right', vertical='center')
left = Alignment(horizontal='left', vertical='center', wrap_text=True)
risk_fill = {'good':'E6F4EA','warn':'FEF3E2','bad':'FDECEC','verify':'EEF2FF'}

# Sheet 1 核心监测
ws1 = wb.active; ws1.title = '核心监测'
titles = ['品类','出货 H1 (台)','动销 H1 (台)','通路缺口 (台)','缺口率','6月末库存(进口商)','库存覆盖月数','风险状态','说明']
ws1.append(titles)
for c in range(1,len(titles)+1):
    cell = ws1.cell(1,c); cell.fill=hdr_fill; cell.font=hdr_font; cell.alignment=center; cell.border=border
for r in rows:
    ws1.append([r['name'], r['sin_h1'], r['sout_h1'], r['gap'], f"{r['gap_rate']*100:.0f}%",
                r['jun_stk'], round(r['cov'],1), r['risk'], r['note']])
    ri = ws1.max_row
    ws1.cell(ri,1).alignment=left
    for c in range(2,8): ws1.cell(ri,c).alignment=right
    rcell = ws1.cell(ri,8); rcell.fill=PatternFill('solid',fgColor=risk_fill[r['rk']]); rcell.alignment=center; rcell.font=Font(bold=True)
    ws1.cell(ri,9).alignment=left
    for c in range(1,len(titles)+1): ws1.cell(ri,c).border=border
widths=[16,13,13,13,9,16,14,12,46]
for i,w in enumerate(widths,1): ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w

# Sheet 2 月度动销
ws2 = wb.create_sheet('月度动销SO')
ws2.append(['品类']+MONTHS+['H1合计','出货H1','通路缺口'])
for c in range(1,11):
    cell=ws2.cell(1,c); cell.fill=hdr_fill; cell.font=hdr_font; cell.alignment=center; cell.border=border
for r in rows:
    ws2.append([r['name']]+r['sout']+[r['sout_h1'],r['sin_h1'],r['gap']])
    ri=ws2.max_row
    ws2.cell(ri,1).alignment=left
    for c in range(2,11): ws2.cell(ri,c).alignment=right
    for c in range(1,11): ws2.cell(ri,c).border=border
for i,w in enumerate([16,8,8,8,8,8,8,10,10,10],1): ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w

# Sheet 3 分渠道动销
ws3b = wb.create_sheet('分渠道动销')
ws3b.append(['品类']+CHANNELS+['合计'])
for c in range(1,len(CHANNELS)+3):
    cell=ws3b.cell(1,c); cell.fill=hdr_fill; cell.font=hdr_font; cell.alignment=center; cell.border=border
for r in rows:
    ws3b.append([r['name']]+chan_h1[r['sku']]+[r['sout_h1']])
    ri=ws3b.max_row
    ws3b.cell(ri,1).alignment=left
    for c in range(2,len(CHANNELS)+3): ws3b.cell(ri,c).alignment=right
    for c in range(1,len(CHANNELS)+3): ws3b.cell(ri,c).border=border
ws3b.append(['渠道合计']+chan_tot+[tot_sout])
ri=ws3b.max_row
for c in range(1,len(CHANNELS)+3):
    cell=ws3b.cell(ri,c); cell.font=Font(bold=True); cell.fill=PatternFill('solid',fgColor='F2F4F7'); cell.alignment=center if c==1 else right; cell.border=border
for i,w in enumerate([16,10,10,10,10,10,10],1): ws3b.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w

# Sheet 4 说明
ws3 = wb.create_sheet('说明')
notes = [
 '口径与数据质量说明',
 '1. 双口径：出货(Sell-in) 来自进口商 Cristallino 发货台账；动销(Sell-out) 为 M.H / ALM / KSP / 官网 / 5家直营店零售合计。',
 '2. 库存覆盖月数 = 进口商 6月末库存 ÷ 月均零售动销(H1/6)。本台账仅含进口商库存，无零售渠道期末库存，用于相对判断。',
 '3. Hair Removal 出货2328台(2月单月1442台为H1最大单)，5渠道零售仅24台。周会提及商超大宗先例，疑走表外通道，待核实Cristallino Sales列口径。',
 '4. 数据质量：CRISTALINO 出货含负值(Air style 4月 -25，疑似退货)，按原值计入；空单元格按0；Hair Removal 库存4/5月为1、6月740，登记不一致。',
 '5. 由 update_pc_monitor.py 一键生成，每月替换源台账重跑即可。',
]
for i,t in enumerate(notes,1):
    ws3.cell(i,1,t)
    if i==1: ws3.cell(i,1).font=Font(bold=True,size=13)
    else: ws3.cell(i,1).alignment=left
ws3.column_dimensions['A'].width=120

wb.save(out_xlsx)
print('XLSX ->', out_xlsx)
print(f'校验: 总出货={tot_sin} 总动销={tot_sout} 总缺口={tot_gap} 动销率={tot_rate*100:.1f}%')
