"""Build the HADP unit-performance model as a formula-driven Excel workbook.

Usage: python3 -I build_xlsx.py <HADP_Unit-wise_data.xlsx | df.pkl> <out.xlsx> [Format_Excel_Output_.xlsx]
With the company format file, the first sheet ("Sheet1") reproduces that format and holds the output.
Raw OTA data is written as-is (including text anomalies); every metric, flag,
score and summary is an Excel formula so the workbook recalculates on edit.
"""
import sys, math, datetime as dt
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as CL
sys.path.insert(0, __file__.rsplit('/', 1)[0])
from archetype import archetype
from output_sheet import write_output

SRC, OUT = sys.argv[1], sys.argv[2]
TEMPLATE = sys.argv[3] if len(sys.argv) > 3 else None
if SRC.endswith('.xlsx'):   # raw OTA export: title rows above the header, data in B:N
    df = pd.read_excel(SRC, header=3, usecols='B:N')
    df.columns = ['unit','activity','sector','division','district','status','since','unit_cost','subsidy',
                  'persondays','revenue','profit','training']
else:
    df = pd.read_pickle(SRC)
df = df[['unit','activity','sector','division','district','status','since','unit_cost','subsidy','persondays','revenue','profit','training']].copy()

PD_CAP, PEER_MIN = 3650, 30
# ---------- mirror the Excel DQ rule in Python (only to sort Data by peer group) ----------
num = lambda s: s.map(lambda x: isinstance(x, (int, float)) and not (isinstance(x, float) and math.isnan(x)))
cost_ok, sub_ok, pd_ok = num(df.unit_cost), num(df.subsidy), num(df.persondays)
c = pd.to_numeric(df.unit_cost.where(cost_ok), errors='coerce')
s = pd.to_numeric(df.subsidy.where(sub_ok), errors='coerce')
p = pd.to_numeric(df.persondays.where(pd_ok), errors='coerce')
func = df.status.eq('Unit Functional')
valid = (func & df.revenue.notna() & df.profit.notna() & pd_ok & cost_ok & sub_ok
         & (c > 0) & (s > 0) & ~(s > c) & ~(df.profit > df.revenue) & ~(p > PD_CAP))
df['_valid'] = valid
act = (df.groupby(['sector','activity']).agg(units=('unit','size'), valid=('_valid','sum'),
       vsub=('subsidy', lambda x: 0)).reset_index())
act['vsub'] = act.apply(lambda r: s[(df.activity == r.activity) & valid].sum(), axis=1)
pooled = act[act.valid < PEER_MIN].groupby('sector').valid.sum()
def peer(r):
    if r.valid >= PEER_MIN: return r.activity
    return f"{r.sector} – pooled" if pooled.get(r.sector, 0) >= PEER_MIN else "Cross-sector – pooled"
act['peer'] = act.apply(peer, axis=1)
act['arch'] = act.activity.map(archetype)
act = act.sort_values(['sector','vsub'], ascending=[True, False]).reset_index(drop=True)
df['_peer'] = df.activity.map(dict(zip(act.activity, act.peer)))
df = df.sort_values(['_peer','activity','unit']).reset_index(drop=True)
peers = sorted(df._peer.unique(), key=lambda x: (x.endswith('pooled'), x))
print('valid', int(valid.sum()), 'peers', len(peers), 'activities', len(act))

N = len(df); R0, R1 = 2, N + 1          # data rows on 'Data'
A0, A1 = 5, 5 + len(act) - 1            # activity rows
P0, P1 = 5, 5 + len(peers) - 1          # peer rows

# ---------- styles ----------
F = 'Arial'
f_base = Font(name=F, size=10)
f_bold = Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=14, bold=True, color='6D2E46')
f_sub = Font(name=F, size=10, italic=True, color='595959')
f_hdr = Font(name=F, size=10, bold=True, color='FFFFFF')
f_in = Font(name=F, size=10, color='0000FF')
f_link = Font(name=F, size=10, color='008000')
fill_hdr = PatternFill('solid', fgColor='6D2E46')
fill_sec = PatternFill('solid', fgColor='F2E6EA')
fill_key = PatternFill('solid', fgColor='FFFF00')
wrap = Alignment(wrap_text=True, vertical='top')
thin = Side(style='thin', color='BFBFBF')
NF = {'int': '#,##0;(#,##0);-', 'pct': '0.0%;(0.0%);-', 'x': '0.00"x";(0.00"x");-', 'cr': '#,##0.00;(#,##0.00);-',
      'rs': '#,##0;(#,##0);-', 'd1': '#,##0.0;(#,##0.0);-', 'd2': '0.00;(0.00);-', 'pp': '+0.0" pp";-0.0" pp";-',
      'date': 'dd-mmm-yyyy', 'sc': '0.0'}

wb = Workbook(write_only=True)

def cell(ws, v, font=None, fmt=None, fill=None, align=None, comment=None):
    x = WriteOnlyCell(ws, value=v)
    x.font = font or f_base
    if fmt: x.number_format = NF.get(fmt, fmt)
    if fill: x.fill = fill
    if align: x.alignment = align
    if comment: x.comment = Comment(comment, 'Model')
    return x

def hdr(ws, labels):
    return [cell(ws, l, f_hdr, fill=fill_hdr, align=Alignment(wrap_text=True, vertical='center')) for l in labels]

def name(n, ref):
    wb.defined_names[n] = DefinedName(n, attr_text=ref)

def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[CL(i)].width = w

# ---------- sheet order ----------
sh = {k: wb.create_sheet(k) for k in (['Sheet1'] if TEMPLATE else []) + ['README','Inputs','Slide_Numbers','Portfolio','Patterns','Tiers',
                                       'Reallocation','DQ','Activity','Peers','Top_Bottom','Data']}

# ---------- Data named ranges ----------
DCOLS = {'d_unit':'A','d_act':'B','d_sector':'C','d_div':'D','d_dist':'E','d_status':'F','d_since':'G',
         'd_rev':'K','d_profit':'L','d_train':'M','d_actrow':'N','d_peer':'O','d_arch':'P','d_func':'Q','d_cost':'R',
         'd_sub':'S','d_pd':'T','d_dq':'U','d_valid':'V','d_excess':'W','d_roi':'X','d_pdl':'Y','d_turn':'Z',
         'd_band':'AA','d_peerrow':'AB','d_sc_inc':'AC','d_sc_job':'AD','d_sc_ast':'AE','d_upi':'AF','d_upi2':'AG',
         'd_tier':'AH','d_seg':'AI','d_lnroi':'AJ','d_key':'AK'}
for n_, col in DCOLS.items():
    name(n_, f"Data!${col}${R0}:${col}${R1}")
name('act_name', f"Activity!$A${A0}:$A${A1}"); name('act_arch', f"Activity!$C${A0}:$C${A1}")
name('act_peer', f"Activity!$I${A0}:$I${A1}")
name('peer_name', f"Peers!$A${P0}:$A${P1}"); name('peer_inc', f"Peers!$E${P0}:$M${P1}")
name('peer_job', f"Peers!$N${P0}:$V${P1}"); name('peer_ast', f"Peers!$W${P0}:$AE${P1}")

# ======================= Inputs =======================
ws = sh['Inputs']; widths(ws, [52, 14, 90])
ws.append([cell(ws, 'Inputs & assumptions', f_title)])
ws.append([cell(ws, 'Blue = editable input; yellow = key lever. Every calculation in the workbook reads from these cells.', f_sub)])
ws.append([])
ws.append(hdr(ws, ['Parameter', 'Value', 'Rationale / source']))
inputs = [  # row 5 onwards: (label, value, fmt, name, rationale, key)
 ('Weight – Income return (annual profit ÷ sanctioned subsidy)', 0.5, 'pct', 'w_inc', 'HADP goal #1 is raising agri GSDP share. Profit is the value retained by the household and the best OTA proxy for value added; it also shows whether a unit survives once subsidy ends. Hence the highest weight.', True),
 ('Weight – Employment intensity (person-days per ₹1 lakh subsidy)', 0.3, 'pct', 'w_job', 'HADP goal #2. Weighted below income because OTA person-days are self-reported, include family labour and are hard to verify. Only weakly correlated with income (see Patterns), so it adds independent information.', True),
 ('Weight – Asset productivity (revenue ÷ unit cost)', 0.2, 'pct', 'w_ast', 'HADP goal #3 (value chains): output pushed into the value chain per rupee of total asset cost, including the beneficiary\'s share. Partly overlaps income, so lowest weight.', True),
 ('Check – weights sum to 100%', '=SUM(B5:B7)', 'pct', None, 'Must equal 100%.', False),
 ('Sensitivity weight – Income (jobs-first view)', 0.3, 'pct', 'w2_inc', 'Alternative weighting used only to test how stable the ranking is when employment is prioritised.', False),
 ('Sensitivity weight – Employment (jobs-first view)', 0.5, 'pct', 'w2_job', '', False),
 ('Sensitivity weight – Asset productivity (jobs-first view)', 0.2, 'pct', 'w2_ast', '', False),
 (None,),
 ('High-performer threshold (UPI ≥)', 70, 'int', 't_high', 'UPI is 0–100 vs peers in the same activity. ≥70 ≈ top fifth of scored units.', True),
 ('Low-performer threshold (UPI <)', 30, 'int', 't_low', '<30 ≈ bottom fifth of scored units.', True),
 (None,),
 ('Person-days plausibility cap (per unit per year)', PD_CAP, 'int', 'pd_cap', '10 full-time workers × 365 days. Household-scale units above this are treated as entry errors.', False),
 ('Minimum decision-grade units for an activity to be its own peer group', PEER_MIN, 'int', 'peer_min', 'Smaller activities are pooled by sector (or across sectors) so percentiles are stable. If you change this, re-sort Data by column O.', False),
 (None,),
 ('Haircut on recipient-activity returns when money is shifted', 0.25, 'pct', 'haircut', 'Conservative allowance for diminishing returns: the next rupee earns 25% less than the average rupee today.', True),
]
r = 5
for it in inputs:
    if it[0] is None:
        ws.append([]); r += 1; continue
    lbl, val, fmt, nm, why, key = it
    is_formula = isinstance(val, str) and val.startswith('=')
    ws.append([cell(ws, lbl), cell(ws, val, f_base if is_formula else f_in, fmt, fill_key if key else None),
               cell(ws, why, align=wrap)])
    if nm: name(nm, f"Inputs!$B${r}")
    r += 1
ws.append([]); r += 1
ws.append(hdr(ws, ['Ticket-size band (sanctioned subsidy, ₹) – lower bound', 'Label', ''])); r += 1
band_r0 = r
for lo, lbl in [(0, 'a. <₹10k'), (10000, 'b. ₹10k–1L'), (100000, 'c. ₹1L–5L'), (500000, 'd. >₹5L')]:
    ws.append([cell(ws, lo, f_in, 'rs'), cell(ws, lbl, f_in)]); r += 1
name('band_lo', f"Inputs!$A${band_r0}:$A${r-1}"); name('band_lbl', f"Inputs!$B${band_r0}:$B${r-1}")
BANDS = ['a. <₹10k', 'b. ₹10k–1L', 'c. ₹1L–5L', 'd. >₹5L']

# ======================= Data =======================
ws = sh['Data']
ws.freeze_panes = 'C2'
widths(ws, [8, 48, 16, 10, 12, 18, 12, 12, 12, 10, 12, 12, 9,
            6, 30, 22, 6, 12, 12, 9, 24, 6, 12, 10, 10, 9, 12, 6, 8, 8, 8, 8, 8, 18, 30, 8, 12])
heads = ['Unit Number','Support provided for (Activity)','Sector','Division','District Name','Functional Status',
 'Functional Since (Date)','Unit cost (Rs.) [raw]','Sanctioned subsidy (Rs.) [raw]','Annual Employment (Person Days) [raw]',
 'Revenue (Rs.)','Profit (Rs.)','Training Completed (Online LMS)',
 'Activity row','Peer group','Unit archetype','Functional (1/0)','Unit cost (₹, numeric)','Subsidy (₹, numeric)',
 'Person-days (numeric)','Data-quality status','Decision-grade (1/0)','Subsidy above unit cost (₹)',
 'Income return (profit ÷ subsidy)','Person-days per ₹1 lakh subsidy','Asset productivity (revenue ÷ unit cost)',
 'Ticket-size band','Peer row','Score: income (0-100)','Score: jobs (0-100)','Score: asset (0-100)',
 'Unit Performance Index (UPI)','UPI – jobs-first weights','Performance tier','Action segment',
 'ln(1+100×income return)','Rank key']
hc = hdr(ws, heads)
hc[23].comment = Comment('Annual profit per rupee of sanctioned subsidy. 0.25 = unit earns 25 paise of profit per year for every rupee of subsidy (payback 4 years).', 'Model')
hc[31].comment = Comment('Weighted average of the three peer-percentile scores (weights on Inputs). 0 = worst in peer group, 100 = best.', 'Model')
ws.append(hc)

def v_(x):
    if x is None: return None
    if isinstance(x, float) and math.isnan(x): return None
    if isinstance(x, (np.floating,)): return float(x)
    if isinstance(x, (np.integer,)): return int(x)
    if isinstance(x, pd.Timestamp): return x.to_pydatetime()
    return x

blue_raw = None
for i, rw in enumerate(df.itertuples(index=False), start=R0):
    k = str(i)
    since = rw.since if not pd.isna(rw.since) else None
    row = [rw.unit, rw.activity, rw.sector, rw.division, rw.district, rw.status, cell(ws, v_(since), fmt='date') if since is not None else None,
           v_(rw.unit_cost), v_(rw.subsidy), v_(rw.persondays), v_(rw.revenue), v_(rw.profit),
           (rw.training if isinstance(rw.training, str) else None),
           f'=MATCH(B{k},act_name,0)',
           f'=INDEX(act_peer,N{k})',
           f'=INDEX(act_arch,N{k})',
           f'=IF(F{k}="Unit Functional",1,0)',
           f'=IF(ISNUMBER(H{k}),H{k},"")',
           f'=IF(ISNUMBER(I{k}),I{k},"")',
           f'=IF(ISNUMBER(J{k}),J{k},"")',
           (f'=IF(Q{k}=0,"Non-functional",IF(OR(K{k}="",L{k}="",T{k}=""),"Missing performance data",'
            f'IF(OR(R{k}="",S{k}=""),"Subsidy/cost not captured",IF(OR(R{k}<=0,S{k}<=0),"Subsidy/cost not captured",'
            f'IF(S{k}>R{k},"Subsidy > unit cost",IF(L{k}>K{k},"Profit > revenue",IF(T{k}>pd_cap,"Person-days outlier","Valid")))))))'),
           f'=IF(U{k}="Valid",1,0)',
           f'=IF(AND(Q{k}=1,N(R{k})>0,N(S{k})>N(R{k})),N(S{k})-N(R{k}),0)',
           f'=IF(V{k}=1,L{k}/S{k},"")',
           f'=IF(V{k}=1,T{k}/S{k}*100000,"")',
           f'=IF(V{k}=1,K{k}/R{k},"")',
           f'=IF(V{k}=1,LOOKUP(S{k},band_lo,band_lbl),"")',
           f'=IF(V{k}=1,MATCH(O{k},peer_name,0),"")',
           f'=IF(V{k}=1,(COUNTIF(INDEX(peer_inc,AB{k},0),"<"&X{k})+COUNTIF(INDEX(peer_inc,AB{k},0),"<="&X{k}))/18*100,"")',
           f'=IF(V{k}=1,(COUNTIF(INDEX(peer_job,AB{k},0),"<"&Y{k})+COUNTIF(INDEX(peer_job,AB{k},0),"<="&Y{k}))/18*100,"")',
           f'=IF(V{k}=1,(COUNTIF(INDEX(peer_ast,AB{k},0),"<"&Z{k})+COUNTIF(INDEX(peer_ast,AB{k},0),"<="&Z{k}))/18*100,"")',
           f'=IF(V{k}=1,w_inc*AC{k}+w_job*AD{k}+w_ast*AE{k},"")',
           f'=IF(V{k}=1,w2_inc*AC{k}+w2_job*AD{k}+w2_ast*AE{k},"")',
           f'=IF(Q{k}=0,"Non-functional",IF(V{k}=0,"Not scorable (data)",IF(AF{k}>=t_high,"High",IF(AF{k}<t_low,"Low","Mid"))))',
           (f'=IF(Q{k}=0,IF(P{k}="Seasonal input","A2 Non-functional: seasonal input","A1 Non-functional: asset/infra"),'
            f'IF(AND(ISNUMBER(K{k}),K{k}=0),"B Functional, zero revenue",IF(AH{k}="Low","C Earning, low UPI",'
            f'IF(AH{k}="Not scorable (data)","D Data to re-verify","E On track"))))'),
           f'=IF(V{k}=1,LN(1+100*X{k}),"")',
           f'=IF(V{k}=1,AF{k}+A{k}/10^7,"")']
    ws.append(row)
print('data written')

# ======================= Activity =======================
ws = sh['Activity']; ws.freeze_panes = 'B5'
widths(ws, [60, 16, 24, 9, 10, 10, 9, 10, 40, 14, 14, 14, 12, 11, 11, 9, 10, 9, 14, 10, 8, 8, 12, 14])
ws.append([cell(ws, 'Activity scorecard (one row per HADP intervention)', f_title)])
ws.append([cell(ws, 'Money and outcome columns use decision-grade units only (Data!V = 1). Ratios are ratio-of-sums. Archetype (col C, blue) is an analyst classification – edit if needed.', f_sub)])
ws.append([cell(ws, 'Quadrant compares each activity with the portfolio-wide income return and person-days per ₹1 lakh (Portfolio!C10:C11).', f_sub)])
ws.append(hdr(ws, ['Activity','Sector','Unit archetype','Units','Functional','Non-functional %','Decision-grade units',
  'Pooled valid units in sector','Peer group','Subsidy ₹ (decision-grade)','Revenue ₹','Profit ₹','Person-days',
  'Income return (₹ profit / ₹ subsidy)','Person-days per ₹1 lakh','Payback (years)','Zero-revenue % (functional)',
  'Share of subsidy','Quadrant','Mean ln(1+100×ROI)','High %','Low %','Avg subsidy per unit ₹',
  'Non-functional exposure ₹ (est.)']))
for j, a in enumerate(act.itertuples(index=False)):
    k = str(A0 + j)
    ws.append([a.activity, a.sector, cell(ws, a.arch, f_in),
     cell(ws, f'=COUNTIF(d_act,$A{k})', fmt='int'),
     cell(ws, f'=COUNTIFS(d_act,$A{k},d_func,1)', fmt='int'),
     cell(ws, f'=IF(D{k}=0,"",1-E{k}/D{k})', fmt='pct'),
     cell(ws, f'=COUNTIFS(d_act,$A{k},d_valid,1)', fmt='int'),
     cell(ws, f'=SUMIFS($G${A0}:$G${A1},$B${A0}:$B${A1},$B{k},$G${A0}:$G${A1},"<"&peer_min)', fmt='int'),
     f'=IF(G{k}>=peer_min,A{k},IF(H{k}>=peer_min,B{k}&" – pooled","Cross-sector – pooled"))',
     cell(ws, f'=SUMIFS(d_sub,d_act,$A{k},d_valid,1)', fmt='rs'),
     cell(ws, f'=SUMIFS(d_rev,d_act,$A{k},d_valid,1)', fmt='rs'),
     cell(ws, f'=SUMIFS(d_profit,d_act,$A{k},d_valid,1)', fmt='rs'),
     cell(ws, f'=SUMIFS(d_pd,d_act,$A{k},d_valid,1)', fmt='int'),
     cell(ws, f'=IF(J{k}>0,L{k}/J{k},"")', fmt='x'),
     cell(ws, f'=IF(J{k}>0,M{k}/J{k}*100000,"")', fmt='d1'),
     cell(ws, f'=IF(L{k}>0,J{k}/L{k},"")', fmt='d1'),
     cell(ws, f'=IFERROR(COUNTIFS(d_act,$A{k},d_func,1,d_rev,0)/COUNTIFS(d_act,$A{k},d_func,1,d_rev,"<>"),"")', fmt='pct'),
     cell(ws, f'=IF(SUM($J${A0}:$J${A1})>0,J{k}/SUM($J${A0}:$J${A1}),0)', fmt='pct'),
     f'=IF(G{k}<peer_min,"Too few units",IF(AND(N{k}>=port_roi,O{k}>=port_pdl),"Scale",IF(N{k}>=port_roi,"Income engine",IF(O{k}>=port_pdl,"Jobs engine","Redesign"))))',
     cell(ws, f'=IF(G{k}>0,AVERAGEIFS(d_lnroi,d_act,$A{k},d_valid,1),0)', fmt='d2'),
     cell(ws, f'=IF(G{k}>0,COUNTIFS(d_act,$A{k},d_tier,"High")/G{k},"")', fmt='pct'),
     cell(ws, f'=IF(G{k}>0,COUNTIFS(d_act,$A{k},d_tier,"Low")/G{k},"")', fmt='pct'),
     cell(ws, f'=IF(G{k}>0,J{k}/G{k},"")', fmt='rs'),
     cell(ws, f'=(D{k}-E{k})*IF(G{k}>0,J{k}/G{k},0)', fmt='rs')])
ws.append([cell(ws, 'Total', f_bold), None, None,
   cell(ws, f'=SUM(D{A0}:D{A1})', f_bold, 'int'), cell(ws, f'=SUM(E{A0}:E{A1})', f_bold, 'int'), None,
   cell(ws, f'=SUM(G{A0}:G{A1})', f_bold, 'int'), None, None,
   cell(ws, f'=SUM(J{A0}:J{A1})', f_bold, 'rs'), cell(ws, f'=SUM(K{A0}:K{A1})', f_bold, 'rs'),
   cell(ws, f'=SUM(L{A0}:L{A1})', f_bold, 'rs'), cell(ws, f'=SUM(M{A0}:M{A1})', f_bold, 'int')])
ACT_TOT = A1 + 1

# ======================= Peers =======================
ws = sh['Peers']; ws.freeze_panes = 'B5'
widths(ws, [52, 9, 8, 9] + [9] * 27)
ws.append([cell(ws, 'Peer-group percentile cut-offs (decision-grade units only)', f_title)])
ws.append([cell(ws, 'Data is sorted by peer group, so each group is one contiguous block (rows First row … First row + Rows − 1 of the Data ranges). PERCENTILE ignores the blank metric cells of non-decision-grade units.', f_sub)])
ws.append([None, None, None, None, cell(ws, 'Income return – percentile cut-offs', f_bold), *[None]*8,
           cell(ws, 'Person-days per ₹1 lakh – percentile cut-offs', f_bold), *[None]*8,
           cell(ws, 'Asset productivity – percentile cut-offs', f_bold)])
pcts = [round(0.1 * i, 1) for i in range(1, 10)]
row4 = hdr(ws, ['Peer group', 'First row', 'Rows', 'Decision-grade units'])
for _ in range(3):
    for q in pcts:
        x = cell(ws, q, f_hdr, '0%', fill_hdr); row4.append(x)
ws.append(row4)
for j, pg in enumerate(peers):
    k = str(P0 + j)
    row = [pg, cell(ws, f'=MATCH($A{k},d_peer,0)', fmt='int'), cell(ws, f'=COUNTIF(d_peer,$A{k})', fmt='int'),
           cell(ws, f'=COUNTIFS(d_peer,$A{k},d_valid,1)', fmt='int')]
    for rng, c0 in [('d_roi', 5), ('d_pdl', 14), ('d_turn', 23)]:
        for t in range(9):
            colL = CL(c0 + t)
            row.append(cell(ws, f'=IFERROR(PERCENTILE(INDEX({rng},$B{k}):INDEX({rng},$B{k}+$C{k}-1),{colL}$4),"")', fmt='0.00'))
    ws.append(row)

# ======================= Portfolio =======================
ws = sh['Portfolio']; widths(ws, [34, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13])
ws.append([cell(ws, 'Portfolio view – where does a subsidy rupee work hardest?', f_title)])  # 1
ws.append([cell(ws, 'Decision-grade units only. ₹ Cr = ₹ crore (10 million). Income return = annual profit ÷ sanctioned subsidy (ratio of sums).', f_sub)])  # 2
ws.append([])  # 3
ws.append(hdr(ws, ['A. Portfolio totals', 'Value', 'Unit']))  # 4
tot_rows = [
 ('Decision-grade units', '=COUNTIF(d_valid,1)', 'int', 'units'),
 ('Sanctioned subsidy', '=SUMIFS(d_sub,d_valid,1)/10^7', 'cr', '₹ Cr'),
 ('Annual revenue', '=SUMIFS(d_rev,d_valid,1)/10^7', 'cr', '₹ Cr'),
 ('Annual profit', '=SUMIFS(d_profit,d_valid,1)/10^7', 'cr', '₹ Cr'),
 ('Annual person-days', '=SUMIFS(d_pd,d_valid,1)/10^5', 'cr', 'lakh'),
 ('Income return (profit ÷ subsidy)', '=B8/B6', 'x', '₹ per ₹'),
 ('Person-days per ₹1 lakh subsidy', '=B9*10^5/(B6*10^7)*10^5', 'd1', 'person-days'),
]
# rows 5..11 ; fix: B10 income return, B11 pd per lakh
for lbl, f_, fmt, u in tot_rows:
    ws.append([cell(ws, lbl), cell(ws, f_, fmt=fmt), cell(ws, u, f_sub)])
name('port_roi', 'Portfolio!$B$10'); name('port_pdl', 'Portfolio!$B$11')
name('port_sub', 'Portfolio!$B$6'); name('port_profit', 'Portfolio!$B$8'); name('port_pd', 'Portfolio!$B$9')
ws.append([])  # 12
# B. Sector table  rows 13 hdr, 14..20
ws.append(hdr(ws, ['B. Sector', 'Units', 'Functional %', 'Decision-grade units', 'Decision-grade % of functional',
                   'Subsidy ₹ Cr', 'Share of subsidy', 'Profit ₹ Cr', 'Income return', 'Person-days per ₹1L',
                   'Zero-revenue % (functional)', 'Avg UPI', 'Mean ln(1+100×ROI)']))
SECT = sorted(df.sector.unique())
S0 = 14
for j, sct in enumerate(SECT):
    k = str(S0 + j)
    ws.append([sct, cell(ws, f'=COUNTIF(d_sector,$A{k})', fmt='int'),
      cell(ws, f'=COUNTIFS(d_sector,$A{k},d_func,1)/B{k}', fmt='pct'),
      cell(ws, f'=COUNTIFS(d_sector,$A{k},d_valid,1)', fmt='int'),
      cell(ws, f'=D{k}/COUNTIFS(d_sector,$A{k},d_func,1)', fmt='pct'),
      cell(ws, f'=SUMIFS(d_sub,d_sector,$A{k},d_valid,1)/10^7', fmt='cr'),
      cell(ws, f'=F{k}/port_sub', fmt='pct'),
      cell(ws, f'=SUMIFS(d_profit,d_sector,$A{k},d_valid,1)/10^7', fmt='cr'),
      cell(ws, f'=IF(F{k}>0,H{k}/F{k},"")', fmt='x'),
      cell(ws, f'=IF(F{k}>0,SUMIFS(d_pd,d_sector,$A{k},d_valid,1)/(F{k}*100),"")', fmt='d1'),
      cell(ws, f'=COUNTIFS(d_sector,$A{k},d_func,1,d_rev,0)/COUNTIFS(d_sector,$A{k},d_func,1,d_rev,"<>")', fmt='pct'),
      cell(ws, f'=IFERROR(AVERAGEIFS(d_upi,d_sector,$A{k},d_valid,1),"")', fmt='sc'),
      cell(ws, f'=IFERROR(AVERAGEIFS(d_lnroi,d_sector,$A{k},d_valid,1),0)', fmt='d2')])
S1 = S0 + len(SECT) - 1
ws.append([cell(ws, 'Total', f_bold), cell(ws, f'=SUM(B{S0}:B{S1})', f_bold, 'int'),
           cell(ws, f'=SUMPRODUCT(B{S0}:B{S1},C{S0}:C{S1})/B{S1+1}', f_bold, 'pct'),
           cell(ws, f'=SUM(D{S0}:D{S1})', f_bold, 'int'), None,
           cell(ws, f'=SUM(F{S0}:F{S1})', f_bold, 'cr'), cell(ws, f'=SUM(G{S0}:G{S1})', f_bold, 'pct'),
           cell(ws, f'=SUM(H{S0}:H{S1})', f_bold, 'cr'), cell(ws, f'=H{S1+1}/F{S1+1}', f_bold, 'x')])
ws.append([])
# C. Ticket band
B_H = S1 + 3
ws.append(hdr(ws, ['C. Ticket size (sanctioned subsidy)', 'Decision-grade units', 'Subsidy ₹ Cr', 'Share of subsidy',
                   'Profit ₹ Cr', 'Share of profit', 'Person-days (lakh)', 'Share of person-days', 'Income return',
                   'Person-days per ₹1L', 'Zero-revenue %', 'Payback (years)', 'Mean ln(1+100×ROI)']))
B0 = B_H + 1
for j, bl in enumerate(BANDS):
    k = str(B0 + j)
    ws.append([bl, cell(ws, f'=COUNTIF(d_band,$A{k})', fmt='int'),
      cell(ws, f'=SUMIFS(d_sub,d_band,$A{k})/10^7', fmt='cr'), cell(ws, f'=C{k}/port_sub', fmt='pct'),
      cell(ws, f'=SUMIFS(d_profit,d_band,$A{k})/10^7', fmt='cr'), cell(ws, f'=E{k}/port_profit', fmt='pct'),
      cell(ws, f'=SUMIFS(d_pd,d_band,$A{k})/10^5', fmt='cr'), cell(ws, f'=G{k}/port_pd', fmt='pct'),
      cell(ws, f'=IF(C{k}>0,E{k}/C{k},"")', fmt='x'), cell(ws, f'=IF(C{k}>0,G{k}*10^5/(C{k}*100),"")', fmt='d1'),
      cell(ws, f'=IF(B{k}>0,COUNTIFS(d_band,$A{k},d_rev,0)/B{k},"")', fmt='pct'),
      cell(ws, f'=IF(E{k}>0,C{k}/E{k},"")', fmt='d1'),
      cell(ws, f'=IFERROR(AVERAGEIFS(d_lnroi,d_band,$A{k}),0)', fmt='d2')])
B1 = B0 + 3
ws.append([])
# D. Quadrants
Q_H = B1 + 2
ws.append(hdr(ws, ['D. Activity quadrant (vs portfolio average)', '# activities', 'Decision-grade units', 'Subsidy ₹ Cr',
                   'Share of subsidy', 'Profit ₹ Cr', 'Share of profit', 'Person-days (lakh)', 'Share of person-days',
                   'Income return', 'Person-days per ₹1L']))
Q0 = Q_H + 1
QUADS = ['Scale', 'Income engine', 'Jobs engine', 'Redesign', 'Too few units']
qdesc = {'Scale': 'above average on income AND jobs', 'Income engine': 'income above avg, jobs below',
         'Jobs engine': 'jobs above avg, income below', 'Redesign': 'below average on BOTH', 'Too few units': 'fewer than peer_min decision-grade units'}
for j, qd in enumerate(QUADS):
    k = str(Q0 + j)
    ws.append([cell(ws, qd, comment=qdesc[qd]), cell(ws, f'=COUNTIF(Activity!$S${A0}:$S${A1},$A{k})', fmt='int'),
      cell(ws, f'=SUMIFS(Activity!$G${A0}:$G${A1},Activity!$S${A0}:$S${A1},$A{k})', fmt='int'),
      cell(ws, f'=SUMIFS(Activity!$J${A0}:$J${A1},Activity!$S${A0}:$S${A1},$A{k})/10^7', fmt='cr'),
      cell(ws, f'=D{k}/port_sub', fmt='pct'),
      cell(ws, f'=SUMIFS(Activity!$L${A0}:$L${A1},Activity!$S${A0}:$S${A1},$A{k})/10^7', fmt='cr'),
      cell(ws, f'=F{k}/port_profit', fmt='pct'),
      cell(ws, f'=SUMIFS(Activity!$M${A0}:$M${A1},Activity!$S${A0}:$S${A1},$A{k})/10^5', fmt='cr'),
      cell(ws, f'=H{k}/port_pd', fmt='pct'),
      cell(ws, f'=IF(D{k}>0,F{k}/D{k},"")', fmt='x'), cell(ws, f'=IF(D{k}>0,H{k}*10^5/(D{k}*100),"")', fmt='d1')])
Q1 = Q0 + len(QUADS) - 1
ws.append([])
# E. Archetype
E_H = Q1 + 2
ws.append(hdr(ws, ['E. Unit archetype', 'Units', 'Non-functional %', 'Zero-revenue % (functional)', 'Decision-grade units',
                   'Subsidy ₹ Cr', 'Income return', 'Person-days per ₹1L', 'What "performance" should mean']))
E0 = E_H + 1
ARCH = ['Seasonal input', 'Quick-yield asset', 'Long-gestation asset', 'Collective / market infra']
amean = {'Seasonal input': 'Yield / income per season (not "functional" status)',
         'Quick-yield asset': '12-month income return vs peer benchmark',
         'Long-gestation asset': 'Progress vs gestation curve (milestones), income from year 2-3',
         'Collective / market infra': 'Farmers served & volume handled, not owner profit alone'}
for j, ar in enumerate(ARCH):
    k = str(E0 + j)
    ws.append([ar, cell(ws, f'=COUNTIF(d_arch,$A{k})', fmt='int'),
      cell(ws, f'=1-COUNTIFS(d_arch,$A{k},d_func,1)/B{k}', fmt='pct'),
      cell(ws, f'=COUNTIFS(d_arch,$A{k},d_func,1,d_rev,0)/COUNTIFS(d_arch,$A{k},d_func,1,d_rev,"<>")', fmt='pct'),
      cell(ws, f'=COUNTIFS(d_arch,$A{k},d_valid,1)', fmt='int'),
      cell(ws, f'=SUMIFS(d_sub,d_arch,$A{k},d_valid,1)/10^7', fmt='cr'),
      cell(ws, f'=SUMIFS(d_profit,d_arch,$A{k},d_valid,1)/10^7/F{k}', fmt='x'),
      cell(ws, f'=SUMIFS(d_pd,d_arch,$A{k},d_valid,1)/(F{k}*100)', fmt='d1'),
      cell(ws, amean[ar])])
E1 = E0 + 3
PORT = dict(S0=S0, S1=S1, B0=B0, B1=B1, Q0=Q0, Q1=Q1, E0=E0, E1=E1)

# ======================= Patterns =======================
ws = sh['Patterns']; widths(ws, [30, 14, 12, 12, 13, 12, 10, 10, 12, 12, 13])
ws.append([cell(ws, 'Patterns – what drives performance?', f_title)])  # 1
ws.append([cell(ws, 'Variance decomposition: share of the variation in unit income return (log scale, decision-grade units) explained by each grouping (η², between-group ÷ total sum of squares).', f_sub)])  # 2
ws.append([])  # 3
ws.append(hdr(ws, ['A. Driver', 'Groups', 'η² (variance explained)', 'Reading']))  # 4
# rows 5..9 filled after district/training tables known: we reference fixed rows computed below
DIST = df[['division', 'district']].drop_duplicates().sort_values(['division', 'district']).values.tolist()
D_H = 17; D0 = D_H + 1; D1 = D0 + len(DIST) - 1
T_H = D1 + 3; T0 = T_H + 1; T1 = T0 + 2
grand = 'AVERAGE(d_lnroi)'; tss = 'DEVSQ(d_lnroi)'
eta = [
 ('What is funded – Activity', f'=COUNTIF(Activity!$G${A0}:$G${A1},">0")',
  f'=SUMPRODUCT(Activity!$G${A0}:$G${A1},(Activity!$T${A0}:$T${A1}-{grand})^2)/{tss}'),
 ('What is funded – Sector', f'={len(SECT)}',
  f'=SUMPRODUCT(Portfolio!$D${S0}:$D${S1},(Portfolio!$M${S0}:$M${S1}-{grand})^2)/{tss}'),
 ('How big – Ticket size', '=4',
  f'=SUMPRODUCT(Portfolio!$B${B0}:$B${B1},(Portfolio!$M${B0}:$M${B1}-{grand})^2)/{tss}'),
 ('Where – District', f'={len(DIST)}',
  f'=SUMPRODUCT($J${D0}:$J${D1},($K${D0}:$K${D1}-{grand})^2)/{tss}'),
 ('Who – LMS training status', '=3',
  f'=SUMPRODUCT($E${T0}:$E${T1},($I${T0}:$I${T1}-{grand})^2)/{tss}'),
]
reading = ['Activity choice explains most of the variation', 'Sector is a coarse version of activity',
           'Bigger tickets earn less per rupee', 'Geography explains very little', 'Training status explains almost nothing']
for (lbl, g, f_), rd in zip(eta, reading):
    ws.append([lbl, cell(ws, g, fmt='int'), cell(ws, f_, fmt='pct'), cell(ws, rd, f_sub)])
ws.append([])  # 10
ws.append(hdr(ws, ['B. Income vs jobs trade-off', 'Value', '', 'Reading']))  # 11
ws.append(['Correlation: income score vs jobs score (units)', cell(ws, '=CORREL(d_sc_inc,d_sc_job)', fmt='d2'), None,
           cell(ws, 'Weak link: units that earn more do not necessarily employ more, so weights matter', f_sub)])  # 12
ws.append(['High performers that stay High under jobs-first weights', cell(ws, '=COUNTIFS(d_upi,">="&t_high,d_upi2,">="&t_high)/COUNTIF(d_upi,">="&t_high)', fmt='pct'), None,
           cell(ws, 'Ranking is fairly robust to the income-vs-jobs weighting choice', f_sub)])  # 13
ws.append(['Low performers that stay Low under jobs-first weights', cell(ws, '=COUNTIFS(d_upi,"<"&t_low,d_upi2,"<"&t_low)/COUNTIF(d_upi,"<"&t_low)', fmt='pct'), None, None])  # 14
ws.append([])  # 15
ws.append([cell(ws, 'C. District view (performance is benchmarked within activity, so district averages are mix-adjusted)', f_bold)])  # 16
ws.append(hdr(ws, ['District', 'Division', 'Units', 'Functional %', 'Decision-grade % (functional)', 'Avg UPI',
                   'High %', 'Low %', 'Zero-revenue % (functional)', 'Decision-grade units', 'Mean ln(1+100×ROI)']))  # 17
for j, (dv, ds) in enumerate(DIST):
    k = str(D0 + j)
    ws.append([ds, dv, cell(ws, f'=COUNTIF(d_dist,$A{k})', fmt='int'),
      cell(ws, f'=COUNTIFS(d_dist,$A{k},d_func,1)/C{k}', fmt='pct'),
      cell(ws, f'=J{k}/COUNTIFS(d_dist,$A{k},d_func,1)', fmt='pct'),
      cell(ws, f'=AVERAGEIFS(d_upi,d_dist,$A{k},d_valid,1)', fmt='sc'),
      cell(ws, f'=COUNTIFS(d_dist,$A{k},d_tier,"High")/J{k}', fmt='pct'),
      cell(ws, f'=COUNTIFS(d_dist,$A{k},d_tier,"Low")/J{k}', fmt='pct'),
      cell(ws, f'=COUNTIFS(d_dist,$A{k},d_func,1,d_rev,0)/COUNTIFS(d_dist,$A{k},d_func,1,d_rev,"<>")', fmt='pct'),
      cell(ws, f'=COUNTIFS(d_dist,$A{k},d_valid,1)', fmt='int'),
      cell(ws, f'=AVERAGEIFS(d_lnroi,d_dist,$A{k},d_valid,1)', fmt='d2')])
ws.append([cell(ws, 'Range across districts', f_bold), None, None,
           cell(ws, f'=MAX(D{D0}:D{D1})-MIN(D{D0}:D{D1})', f_bold, 'pct'),
           cell(ws, f'=MAX(E{D0}:E{D1})-MIN(E{D0}:E{D1})', f_bold, 'pct'),
           cell(ws, f'=MAX(F{D0}:F{D1})-MIN(F{D0}:F{D1})', f_bold, 'sc'),
           cell(ws, f'=MAX(G{D0}:G{D1})-MIN(G{D0}:G{D1})', f_bold, 'pct'),
           cell(ws, f'=MAX(H{D0}:H{D1})-MIN(H{D0}:H{D1})', f_bold, 'pct')])  # D1+1
ws.append([])  # D1+2
ws.append(hdr(ws, ['D. LMS training status', 'Units', 'Functional %', 'Avg UPI', 'Decision-grade units', 'High %', 'Low %',
                   'Zero-revenue % (functional)', 'Mean ln(1+100×ROI)']))  # T_H
for j, (lbl, crit) in enumerate([('Yes', '"Yes"'), ('No', '"No"'), ('Not recorded', '""')]):
    k = str(T0 + j)
    ws.append([lbl, cell(ws, f'=COUNTIF(d_train,{crit})', fmt='int'),
      cell(ws, f'=COUNTIFS(d_train,{crit},d_func,1)/B{k}', fmt='pct'),
      cell(ws, f'=IFERROR(AVERAGEIFS(d_upi,d_train,{crit},d_valid,1),"")', fmt='sc'),
      cell(ws, f'=COUNTIFS(d_train,{crit},d_valid,1)', fmt='int'),
      cell(ws, f'=IF(E{k}>0,COUNTIFS(d_train,{crit},d_tier,"High")/E{k},"")', fmt='pct'),
      cell(ws, f'=IF(E{k}>0,COUNTIFS(d_train,{crit},d_tier,"Low")/E{k},"")', fmt='pct'),
      cell(ws, f'=COUNTIFS(d_train,{crit},d_func,1,d_rev,0)/COUNTIFS(d_train,{crit},d_func,1,d_rev,"<>")', fmt='pct'),
      cell(ws, f'=IFERROR(AVERAGEIFS(d_lnroi,d_train,{crit},d_valid,1),0)', fmt='d2')])
ws.append([cell(ws, 'Trained minus untrained', f_bold), None,
           cell(ws, f'=(C{T0}-C{T0+1})*100', f_bold, 'pp'), cell(ws, f'=D{T0}-D{T0+1}', f_bold, '+0.0;-0.0')])  # T1+1
ws.append([])
TS_H = T1 + 3
ws.append(hdr(ws, ['E. Survival by sector', 'Functional % – trained', 'Functional % – not trained', 'Gap (pp)', 'Units with status recorded']))
TS0 = TS_H + 1
for j, sct in enumerate(SECT):
    k = str(TS0 + j)
    ws.append([sct, cell(ws, f'=COUNTIFS(d_sector,$A{k},d_train,"Yes",d_func,1)/COUNTIFS(d_sector,$A{k},d_train,"Yes")', fmt='pct'),
      cell(ws, f'=COUNTIFS(d_sector,$A{k},d_train,"No",d_func,1)/COUNTIFS(d_sector,$A{k},d_train,"No")', fmt='pct'),
      cell(ws, f'=(B{k}-C{k})*100', fmt='pp'),
      cell(ws, f'=COUNTIFS(d_sector,$A{k},d_train,"Yes")+COUNTIFS(d_sector,$A{k},d_train,"No")', fmt='int')])
TS1 = TS0 + len(SECT) - 1
ws.append([])
DV_H = TS1 + 2
ws.append(hdr(ws, ['F. Division', 'Units', 'Functional %', 'Avg UPI']))
for j, dv in enumerate(['JAMMU', 'KASHMIR']):
    k = str(DV_H + 1 + j)
    ws.append([dv, cell(ws, f'=COUNTIF(d_div,$A{k})', fmt='int'), cell(ws, f'=COUNTIFS(d_div,$A{k},d_func,1)/B{k}', fmt='pct'),
               cell(ws, f'=AVERAGEIFS(d_upi,d_div,$A{k},d_valid,1)', fmt='sc')])
PAT = dict(D0=D0, D1=D1, T0=T0, T1=T1, TS0=TS0, TS1=TS1, DV0=DV_H + 1)

# ======================= Tiers =======================
ws = sh['Tiers']; widths(ws, [38, 12, 12, 13, 15, 52, 70])
ws.append([cell(ws, 'Unit segmentation – who is high, who is low, and what to do', f_title)])  # 1
ws.append([cell(ws, 'Tier uses the Unit Performance Index (peer-benchmarked, 0-100). Action segments triage every unit by its failure mode.', f_sub)])  # 2
ws.append([])  # 3
ws.append(hdr(ws, ['A. Performance tier', 'Units', '% of all units', '% of scored units']))  # 4
TIERS = ['High', 'Mid', 'Low', 'Not scorable (data)', 'Non-functional']
for j, t in enumerate(TIERS):
    k = str(5 + j)
    ws.append([t, cell(ws, f'=COUNTIF(d_tier,$A{k})', fmt='int'), cell(ws, f'=B{k}/B10', fmt='pct'),
               cell(ws, f'=IF(ROW()<=7,B{k}/SUM($B$5:$B$7),"")', fmt='pct')])
ws.append([cell(ws, 'Total', f_bold), cell(ws, '=SUM(B5:B9)', f_bold, 'int'), cell(ws, '=SUM(C5:C9)', f_bold, 'pct')])  # 10
ws.append([])  # 11
ws.append(hdr(ws, ['B. Action segment', 'Units', '% of all units', 'Recorded subsidy ₹ Cr', 'Avg recorded subsidy ₹', 'Diagnosis', 'Intervention']))  # 12
SEGS = [
 ('A1 Non-functional: asset/infra', 'Asset built but idle – live-asset mortality, input/power gaps or beneficiary exit',
  '90-day revival drive led by HADP Community Service Providers (CSPs), paid per revived unit; if not revivable within 6 months, transfer asset to an FPO/neighbouring beneficiary and stop the pending back-ended release'),
 ('A2 Non-functional: seasonal input', '"Functional" is the wrong test for one-season inputs (seed, spawn, demo plots, compost bags)',
  'Replace status check with a harvest/yield report each season; time input delivery to the sowing calendar; bundle with one CSP field visit at the critical crop stage'),
 ('B Functional, zero revenue', 'Unit runs but sells nothing – market access failure, or a long-gestation asset not yet yielding',
  'Link to FPO aggregation / buy-back and RBSH/CFC hubs; for orchards, nurseries, heifers and ponds track milestones against a gestation curve instead of revenue'),
 ('C Earning, low UPI', 'Earns, but in the bottom 30 of its own activity – productivity, pricing or scale gap',
  'Pair with a top-quartile "lighthouse" unit of the same activity in the same district; targeted, activity-specific hands-on module (not generic LMS)'),
 ('D Data to re-verify', 'OTA record fails a logic check (missing fields, subsidy > unit cost, profit > revenue)',
  'Re-survey through OTA with hard validations; withhold performance-linked tranche until record is clean'),
 ('E On track', 'Mid/High performer', 'Release remaining tranche on schedule; use High units as demonstration/lighthouse farms'),
]
for j, (sg, dg, iv) in enumerate(SEGS):
    k = str(13 + j)
    ws.append([sg, cell(ws, f'=COUNTIF(d_seg,$A{k})', fmt='int'), cell(ws, f'=B{k}/B10', fmt='pct'),
               cell(ws, f'=SUMIFS(d_sub,d_seg,$A{k})/10^7', fmt='cr'),
               cell(ws, f'=IFERROR(SUMIFS(d_sub,d_seg,$A{k})/COUNTIFS(d_seg,$A{k},d_sub,">0"),"")', fmt='rs'),
               cell(ws, dg, align=wrap), cell(ws, iv, align=wrap)])
ws.append([cell(ws, 'Total', f_bold), cell(ws, '=SUM(B13:B18)', f_bold, 'int'), cell(ws, '=SUM(C13:C18)', f_bold, 'pct'),
           cell(ws, '=SUM(D13:D18)', f_bold, 'cr')])  # 19
ws.append([cell(ws, 'Non-functional units carry no subsidy figure in OTA (back-ended release not yet made). Exposure estimate below = units × average subsidy of functional units in the same activity.', f_sub)])  # 20
ws.append(['Estimated pending subsidy exposure of non-functional units (₹ Cr)',
           cell(ws, f'=SUM(Activity!$X${A0}:$X${A1})/10^7', fmt='cr')])  # 21
ws.append([])  # 22
ws.append(hdr(ws, ['C. Tier mix by archetype', 'Scored units', 'High %', 'Low %', 'Non-functional %']))  # 23
for j, ar in enumerate(ARCH):
    k = str(24 + j)
    ws.append([ar, cell(ws, f'=COUNTIFS(d_arch,$A{k},d_valid,1)', fmt='int'),
               cell(ws, f'=COUNTIFS(d_arch,$A{k},d_tier,"High")/B{k}', fmt='pct'),
               cell(ws, f'=COUNTIFS(d_arch,$A{k},d_tier,"Low")/B{k}', fmt='pct'),
               cell(ws, f'=COUNTIFS(d_arch,$A{k},d_tier,"Non-functional")/COUNTIF(d_arch,$A{k})', fmt='pct')])

# ======================= Reallocation =======================
ws = sh['Reallocation']; widths(ws, [8, 44, 44, 11, 11, 11, 11, 11, 11, 11, 12, 13, 10, 10])
ws.append([cell(ws, 'Re-allocation scenarios – same budget, more impact', f_title)])  # 1
ws.append([cell(ws, 'Returns come from the Activity sheet (decision-grade units). Recipient returns are cut by the haircut on Inputs to allow for diminishing returns. Blue cells are levers.', f_sub)])  # 2
ws.append([])  # 3
ws.append([cell(ws, 'Scenario 1 – No-regret, like-for-like swaps within the same value chain', f_bold)])  # 4
ws.append(hdr(ws, ['#', 'From (reduce)', 'To (expand) – same value chain', '% of From budget shifted', 'From budget ₹ Cr',
  'From income return', 'From person-days / ₹1L', 'To income return', 'To person-days / ₹1L', '₹ Cr shifted',
  'Δ annual profit ₹ Cr', 'Δ annual person-days', 'Income multiple (To ÷ From)', 'Jobs multiple (To ÷ From)']))  # 5
SWAPS = [
 ('Application for Hi-Tech Protected Cultivation of Vegetable Crops', 'Application for Low Cost Protected Cultivation of Vegetable Crops', 0.5),
 ('Satellite Heifer Rearing Unit', 'Application for Assistance to Milk SHGs/FPOs', 0.5),
 ('Application form for establishment of sheep/goat farm (commercial)', 'Application form for Common Facilitation Centres (CFCs)', 0.25),
]
look = lambda colL, ref: f'INDEX(Activity!${colL}${A0}:${colL}${A1},MATCH({ref},act_name,0))'
for j, (fr, to, pc) in enumerate(SWAPS):
    k = str(6 + j)
    ws.append([j + 1, cell(ws, fr, f_in, align=wrap), cell(ws, to, f_in, align=wrap), cell(ws, pc, f_in, 'pct', fill_key),
      cell(ws, f'={look("J", "B"+k)}/10^7', fmt='cr'), cell(ws, f'={look("N", "B"+k)}', fmt='x'),
      cell(ws, f'={look("O", "B"+k)}', fmt='d1'), cell(ws, f'={look("N", "C"+k)}', fmt='x'),
      cell(ws, f'={look("O", "C"+k)}', fmt='d1'), cell(ws, f'=D{k}*E{k}', fmt='cr'),
      cell(ws, f'=J{k}*(H{k}*(1-haircut)-F{k})', fmt='cr'), cell(ws, f'=J{k}*100*(I{k}*(1-haircut)-G{k})', fmt='int'),
      cell(ws, f'=H{k}/F{k}', fmt='d1'), cell(ws, f'=I{k}/G{k}', fmt='d1')])
ws.append([None, cell(ws, 'Total – Scenario 1', f_bold), None, None, None, None, None, None, None,
           cell(ws, '=SUM(J6:J8)', f_bold, 'cr'), cell(ws, '=SUM(K6:K8)', f_bold, 'cr'), cell(ws, '=SUM(L6:L8)', f_bold, 'int')])  # 9
ws.append([None, 'As % of portfolio (subsidy shifted / profit / person-days)', None, None, None, None, None, None, None,
           cell(ws, '=J9/port_sub', fmt='pct'), cell(ws, '=K9/port_profit', fmt='pct'), cell(ws, '=L9/(port_pd*10^5)', fmt='pct')])  # 10
ws.append([])  # 11
ws.append([cell(ws, 'Scenario 2 – Structural: shift part of the "Redesign" quadrant to "Scale" asset activities (seasonal inputs excluded, as their reported profit is hard to attribute to the subsidy)', f_bold)])  # 12
ws.append(hdr(ws, ['', 'Pool', '', '% shifted', 'Budget ₹ Cr', 'Income return', 'Person-days / ₹1L']))  # 13
ws.append([None, 'From: all "Redesign" activities', None, cell(ws, 0.25, f_in, 'pct', fill_key),
   cell(ws, f'=SUMIFS(Activity!$J${A0}:$J${A1},Activity!$S${A0}:$S${A1},"Redesign")/10^7', fmt='cr'),
   cell(ws, f'=SUMIFS(Activity!$L${A0}:$L${A1},Activity!$S${A0}:$S${A1},"Redesign")/(E14*10^7)', fmt='x'),
   cell(ws, f'=SUMIFS(Activity!$M${A0}:$M${A1},Activity!$S${A0}:$S${A1},"Redesign")/(E14*100)', fmt='d1')])  # 14
ws.append([None, 'To: "Scale" activities that build an asset (archetype ≠ Seasonal input)', None, None,
   cell(ws, f'=SUMIFS(Activity!$J${A0}:$J${A1},Activity!$S${A0}:$S${A1},"Scale",Activity!$C${A0}:$C${A1},"<>Seasonal input")/10^7', fmt='cr'),
   cell(ws, f'=SUMIFS(Activity!$L${A0}:$L${A1},Activity!$S${A0}:$S${A1},"Scale",Activity!$C${A0}:$C${A1},"<>Seasonal input")/(E15*10^7)', fmt='x'),
   cell(ws, f'=SUMIFS(Activity!$M${A0}:$M${A1},Activity!$S${A0}:$S${A1},"Scale",Activity!$C${A0}:$C${A1},"<>Seasonal input")/(E15*100)', fmt='d1')])  # 15
ws.append([None, cell(ws, 'Result', f_bold), None, None, cell(ws, '₹ Cr shifted', f_bold), cell(ws, 'Δ profit ₹ Cr', f_bold), cell(ws, 'Δ person-days', f_bold)])  # 16
ws.append([None, 'Scenario 2 impact (absolute)', None, None, cell(ws, '=D14*E14', fmt='cr'),
           cell(ws, '=E17*(F15*(1-haircut)-F14)', fmt='cr'), cell(ws, '=E17*100*(G15*(1-haircut)-G14)', fmt='int')])  # 17
ws.append([None, 'Scenario 2 impact (% of portfolio)', None, None, cell(ws, '=E17/port_sub', fmt='pct'),
           cell(ws, '=F17/port_profit', fmt='pct'), cell(ws, '=G17/(port_pd*10^5)', fmt='pct')])  # 18
ws.append([])  # 19
ws.append([cell(ws, 'Scenario 3 – Performance-linked release for big tickets (protects money, does not change the mix)', f_bold)])  # 20
ws.append(hdr(ws, ['', 'Ticket band', 'Proposed release schedule', 'Share of subsidy', 'Zero-revenue %', 'Payback (yrs)']))  # 21
rel = [('d. >₹5L', '50% on establishment · 25% at 12 months · 25% at 24 months, each tied to OTA-verified revenue vs activity benchmark + signed off-take/market tie-up at sanction'),
       ('c. ₹1L–5L', '70% on establishment · 30% at 12 months on OTA-verified functionality and revenue > 0'),
       ('b. ₹10k–1L', 'As today (single back-ended release), plus geo-tagged OTA photo'),
       ('a. <₹10k', 'As today; replace "functional" test with a season-end yield report')]
for j, (bl, txt) in enumerate(rel):
    k = str(22 + j); pr = str(B0 + BANDS.index(bl))
    ws.append([None, bl, cell(ws, txt, align=wrap), cell(ws, f'=Portfolio!D{pr}', f_link, 'pct'),
               cell(ws, f'=Portfolio!K{pr}', f_link, 'pct'), cell(ws, f'=Portfolio!L{pr}', f_link, 'd1')])

# ======================= DQ =======================
ws = sh['DQ']; widths(ws, [52, 14, 14, 70])
ws.append([cell(ws, 'Data quality – how much of the OTA data is decision-grade?', f_title)])  # 1
ws.append([cell(ws, 'Each functional unit is tested in sequence; the first failed check is recorded in Data!U. A unit is decision-grade only if it passes all checks.', f_sub)])  # 2
ws.append([])  # 3
ws.append(hdr(ws, ['A. Waterfall', 'Units', '% of functional', 'Check applied']))  # 4
ws.append(['All units in OTA', cell(ws, '=COUNT(d_unit)', fmt='int'), None, None])  # 5
ws.append(['less: Non-functional', cell(ws, '=-COUNTIF(d_dq,"Non-functional")', fmt='int'), None, 'Functional Status ≠ "Unit Functional"'])  # 6
ws.append([cell(ws, 'Functional units', f_bold), cell(ws, '=B5+B6', f_bold, 'int'), cell(ws, '=B7/B7', f_bold, 'pct'), None])  # 7
checks = [('Missing performance data', 'Revenue, profit or person-days blank / non-numeric'),
          ('Subsidy/cost not captured', 'Unit cost or subsidy blank, zero or text (e.g. "1.75.500"); includes in-kind support not valued'),
          ('Subsidy > unit cost', 'Subsidy is linked to the benchmark unit cost, so it cannot exceed it'),
          ('Profit > revenue', 'Accounting impossibility'),
          ('Person-days outlier', 'More than the person-days cap on Inputs')]
for j, (ck, why) in enumerate(checks):
    k = str(8 + j)
    ws.append([f'less: {ck}', cell(ws, f'=-COUNTIF(d_dq,"{ck}")', fmt='int'), cell(ws, f'=B{k}/$B$7', fmt='pct'), why])
ws.append([cell(ws, 'Decision-grade units', f_bold), cell(ws, '=SUM(B7:B12)', f_bold, 'int'), cell(ws, '=B13/B7', f_bold, 'pct'),
           cell(ws, 'Cross-check:', f_sub)])  # 13
ws.append(['Cross-check: COUNTIF(Valid)', cell(ws, '=COUNTIF(d_valid,1)', fmt='int'), cell(ws, '=IF(B14=B13,"OK","CHECK")'), None])  # 14
ws.append([])  # 15
ws.append(hdr(ws, ['B. Subsidy recorded above benchmark unit cost', 'Value', '', 'Note']))  # 16
ws.append(['Functional units with subsidy > unit cost (unit cost > 0)', cell(ws, '=COUNTIF(d_excess,">0")', fmt='int'), None, 'Any functional unit, whatever its other checks'])  # 17
ws.append(['Amount recorded above unit cost (₹ Cr)', cell(ws, '=SUM(d_excess)/10^7', fmt='cr'), None, 'Either a data-entry error or an over-sanction – both need an audit trail'])  # 18
ws.append(['Total subsidy recorded for functional units (₹ Cr)', cell(ws, '=SUMIFS(d_sub,d_func,1)/10^7', fmt='cr'), None, None])  # 19
ws.append(['Above-benchmark amount as % of recorded subsidy', cell(ws, '=B18/B19', fmt='pct'), None, None])  # 20
ws.append([])  # 21
ws.append(hdr(ws, ['C. Decision-grade share by sector', 'Functional units', 'Decision-grade %', '']))  # 22
for j, sct in enumerate(SECT):
    k = str(23 + j)
    ws.append([sct, cell(ws, f'=COUNTIFS(d_sector,$A{k},d_func,1)', fmt='int'),
               cell(ws, f'=COUNTIFS(d_sector,$A{k},d_valid,1)/B{k}', fmt='pct')])
r_ = 23 + len(SECT) + 1
ws.append([])
ws.append(hdr(ws, ['D. OTA validation rules to switch on', '', '', 'Why']))
RULES = [('Block save if subsidy > benchmark unit cost', 'Removes the largest error class and flags over-sanction'),
         ('Block save if profit > revenue; require both', 'Accounting identity'),
         ('Numeric-only fields with Indian-format parsing (no "1.75.500")', 'Text entries break every calculation'),
         ('Value in-kind support (seed, demo plots) in ₹ at sanction', 'Otherwise ROI cannot be computed for in-kind schemes'),
         ('Capture baseline income at application', 'Lets HADP measure the increment caused by the subsidy, not total farm income'),
         ('Geo-tagged photo + date check (functional date ≥ sanction date)', 'Cheap verification of functionality')]
for rule, why in RULES:
    ws.append([rule, None, None, why])

# ======================= Top_Bottom =======================
ws = sh['Top_Bottom']; widths(ws, [6, 9, 56, 14, 12, 12, 12, 12, 11, 11, 9])
ws.append([cell(ws, 'Top-20 and bottom-20 units by Unit Performance Index', f_title)])
ws.append([cell(ws, 'Ties broken by unit number. Every unit\'s score is in Data!AF; filter Data by Activity or District for local lists.', f_sub)])
for blk, fn, r0 in [('Top 20 (highest UPI)', 'LARGE', 4), ('Bottom 20 (lowest UPI)', 'SMALL', 27)]:
    ws.append([cell(ws, blk, f_bold)])
    ws.append(hdr(ws, ['Rank', 'Unit No', 'Activity', 'District', 'Subsidy ₹', 'Profit ₹', 'Revenue ₹', 'Person-days',
                       'Income return', 'PD per ₹1L', 'UPI']))
    for rk in range(1, 21):
        m = f'MATCH({fn}(d_key,$A{{r}}),d_key,0)'
        k = r0 + rk
        mm = m.format(r=k)
        ws.append([rk, cell(ws, f'=INDEX(d_unit,{mm})', fmt='0'), f'=INDEX(d_act,{mm})', f'=INDEX(d_dist,{mm})',
                   cell(ws, f'=INDEX(d_sub,{mm})', fmt='rs'), cell(ws, f'=INDEX(d_profit,{mm})', fmt='rs'),
                   cell(ws, f'=INDEX(d_rev,{mm})', fmt='rs'), cell(ws, f'=INDEX(d_pd,{mm})', fmt='int'),
                   cell(ws, f'=INDEX(d_roi,{mm})', fmt='x'), cell(ws, f'=INDEX(d_pdl,{mm})', fmt='d1'),
                   cell(ws, f'=INDEX(d_upi,{mm})', fmt='sc')])
    if r0 == 4:
        ws.append([])

# ======================= Slide_Numbers =======================
ws = sh['Slide_Numbers']; widths(ws, [6, 70, 14, 30])
ws.append([cell(ws, 'Every number on the slide, linked to the cell that calculates it', f_title)])
ws.append([cell(ws, 'Green = live link to another sheet. Slide footnote references use the IDs in column A.', f_sub)])
ws.append(hdr(ws, ['ID', 'Slide element', 'Value', 'Source']))
pr = lambda b: str(B0 + BANDS.index(b))
qr = lambda q: str(Q0 + QUADS.index(q))
SN = [
 ('1', 'Units in OTA', '=DQ!B5', 'int', 'DQ!B5'),
 ('2', 'Functional units', '=DQ!B7', 'int', 'DQ!B7'),
 ('3', 'Non-functional units', '=-DQ!B6', 'int', 'DQ!B6'),
 ('4', 'Non-functional share of all units', '=-DQ!B6/DQ!B5', 'pct', 'DQ'),
 ('5', 'Decision-grade units', '=DQ!B13', 'int', 'DQ!B13'),
 ('6', 'Decision-grade share of functional units', '=DQ!C13', 'pct', 'DQ!C13'),
 ('7', 'Subsidy recorded above unit cost (₹ Cr)', '=DQ!B18', 'cr', 'DQ!B18'),
 ('8', 'Units with subsidy above unit cost', '=DQ!B17', 'int', 'DQ!B17'),
 ('9', 'Portfolio income return (₹ profit per ₹ subsidy)', '=Portfolio!B10', 'x', 'Portfolio!B10'),
 ('10', 'Portfolio person-days per ₹1 lakh', '=Portfolio!B11', 'd1', 'Portfolio!B11'),
 ('11', '>₹5L tickets – share of subsidy', f'=Portfolio!D{pr("d. >₹5L")}', 'pct', f'Portfolio!D{pr("d. >₹5L")}'),
 ('12', '>₹5L tickets – share of profit', f'=Portfolio!F{pr("d. >₹5L")}', 'pct', f'Portfolio!F{pr("d. >₹5L")}'),
 ('13', '>₹5L tickets – share of person-days', f'=Portfolio!H{pr("d. >₹5L")}', 'pct', f'Portfolio!H{pr("d. >₹5L")}'),
 ('14', '>₹5L tickets – income return', f'=Portfolio!I{pr("d. >₹5L")}', 'x', ''),
 ('15', '>₹5L tickets – zero-revenue %', f'=Portfolio!K{pr("d. >₹5L")}', 'pct', ''),
 ('16', '>₹5L tickets – payback years', f'=Portfolio!L{pr("d. >₹5L")}', 'd1', ''),
 ('17', '₹1L–5L – share of subsidy', f'=Portfolio!D{pr("c. ₹1L–5L")}', 'pct', ''),
 ('18', '₹1L–5L – share of profit', f'=Portfolio!F{pr("c. ₹1L–5L")}', 'pct', ''),
 ('19', '₹1L–5L – share of person-days', f'=Portfolio!H{pr("c. ₹1L–5L")}', 'pct', ''),
 ('20', '₹10k–1L – share of subsidy', f'=Portfolio!D{pr("b. ₹10k–1L")}', 'pct', ''),
 ('21', '₹10k–1L – share of profit', f'=Portfolio!F{pr("b. ₹10k–1L")}', 'pct', ''),
 ('22', '₹10k–1L – share of person-days', f'=Portfolio!H{pr("b. ₹10k–1L")}', 'pct', ''),
 ('23', '<₹10k – share of subsidy', f'=Portfolio!D{pr("a. <₹10k")}', 'pct', ''),
 ('24', '<₹10k – share of profit', f'=Portfolio!F{pr("a. <₹10k")}', 'pct', ''),
 ('25', '<₹10k – share of person-days', f'=Portfolio!H{pr("a. <₹10k")}', 'pct', ''),
 ('26', 'Redesign quadrant – # activities', f'=Portfolio!B{qr("Redesign")}', 'int', ''),
 ('27', 'Redesign quadrant – share of subsidy', f'=Portfolio!E{qr("Redesign")}', 'pct', ''),
 ('28', 'Redesign quadrant – share of profit', f'=Portfolio!G{qr("Redesign")}', 'pct', ''),
 ('29', 'Redesign quadrant – share of person-days', f'=Portfolio!I{qr("Redesign")}', 'pct', ''),
 ('30', 'Scale quadrant – share of subsidy', f'=Portfolio!E{qr("Scale")}', 'pct', ''),
 ('31', 'Scale quadrant – share of profit', f'=Portfolio!G{qr("Scale")}', 'pct', ''),
 ('32', 'Scale quadrant – share of person-days', f'=Portfolio!I{qr("Scale")}', 'pct', ''),
 ('33', 'η² Activity', '=Patterns!C5', 'pct', 'Patterns!C5'),
 ('34', 'η² Ticket size', '=Patterns!C7', 'pct', 'Patterns!C7'),
 ('35', 'η² District', '=Patterns!C8', 'pct', 'Patterns!C8'),
 ('36', 'η² Training', '=Patterns!C9', 'pct', 'Patterns!C9'),
 ('37', 'Correlation income score vs jobs score', '=Patterns!B12', 'd2', 'Patterns!B12'),
 ('38', 'High performers stable under jobs-first weights', '=Patterns!B13', 'pct', 'Patterns!B13'),
 ('39', 'Training: functional % gap trained − untrained (pp)', f'=Patterns!C{T1+1}', 'pp', ''),
 ('40', 'Training: UPI gap trained − untrained (points)', f'=Patterns!D{T1+1}', 'd1', ''),
 ('41', 'Sericulture survival gap (pp)', f'=Patterns!D{TS0 + SECT.index("Sericulture")}', 'pp', ''),
 ('42', 'Animal Husbandry survival gap (pp)', f'=Patterns!D{TS0 + SECT.index("Animal Husbandry")}', 'pp', ''),
 ('43', 'District functional-rate range (pp)', f'=Patterns!D{D1+1}*100', 'd1', ''),
 ('44', 'District avg UPI range (points)', f'=Patterns!F{D1+1}', 'd1', ''),
 ('45', 'High performers (units)', '=Tiers!B5', 'int', 'Tiers!B5'),
 ('46', 'Low performers (units)', '=Tiers!B7', 'int', 'Tiers!B7'),
 ('47', 'High share of scored units', '=Tiers!D5', 'pct', ''),
 ('48', 'Low share of scored units', '=Tiers!D7', 'pct', ''),
 ('49', 'Segment A1 non-functional asset units', '=Tiers!B13', 'int', ''),
 ('50', 'Segment A2 non-functional seasonal-input units', '=Tiers!B14', 'int', ''),
 ('51', 'Segment B functional zero-revenue units', '=Tiers!B15', 'int', ''),
 ('52', 'Segment C earning but low UPI', '=Tiers!B16', 'int', ''),
 ('53', 'Segment D data to re-verify', '=Tiers!B17', 'int', ''),
 ('54', 'Non-functional rate – seasonal input', f'=Portfolio!C{E0}', 'pct', ''),
 ('55', 'Non-functional rate – quick-yield asset', f'=Portfolio!C{E0+1}', 'pct', ''),
 ('56', 'Zero-revenue % – long-gestation asset', f'=Portfolio!D{E0+2}', 'pct', ''),
 ('57', 'Zero-revenue % – quick-yield asset', f'=Portfolio!D{E0+1}', 'pct', ''),
 ('58', 'Swap 1 income multiple (low-cost ÷ hi-tech polyhouse)', '=Reallocation!M6', 'd1', ''),
 ('59', 'Swap 1 jobs multiple', '=Reallocation!N6', 'd1', ''),
 ('60', 'Swap 2 income multiple (milk SHG/FPO ÷ heifer unit)', '=Reallocation!M7', 'd1', ''),
 ('61', 'Swap 2 jobs multiple', '=Reallocation!N7', 'd1', ''),
 ('62', 'Swap 3 income multiple (CFC ÷ commercial sheep farm)', '=Reallocation!M8', 'd1', ''),
 ('63', 'Swap 3 jobs multiple', '=Reallocation!N8', 'd1', ''),
 ('64', 'Scenario 1 ₹ Cr shifted', '=Reallocation!J9', 'cr', ''),
 ('65', 'Scenario 1 share of budget shifted', '=Reallocation!J10', 'pct', ''),
 ('66', 'Scenario 1 Δ profit ₹ Cr / yr', '=Reallocation!K9', 'cr', ''),
 ('67', 'Scenario 1 Δ profit %', '=Reallocation!K10', 'pct', ''),
 ('68', 'Scenario 1 Δ person-days', '=Reallocation!L9', 'int', ''),
 ('69', 'Scenario 1 Δ person-days %', '=Reallocation!L10', 'pct', ''),
 ('70', 'Scenario 2 ₹ Cr shifted', '=Reallocation!E17', 'cr', ''),
 ('71', 'Scenario 2 Δ profit %', '=Reallocation!F18', 'pct', ''),
 ('72', 'Scenario 2 Δ person-days %', '=Reallocation!G18', 'pct', ''),
 ('73', 'Scenario 2 Δ profit ₹ Cr', '=Reallocation!F17', 'cr', ''),
 ('74', 'Scenario 2 Δ person-days', '=Reallocation!G17', 'int', ''),
 ('75', 'Hi-tech polyhouse income return', '=Reallocation!F6', 'x', ''),
 ('76', 'Low-cost polyhouse income return', '=Reallocation!H6', 'x', ''),
 ('77', 'Satellite heifer income return', '=Reallocation!F7', 'x', ''),
 ('78', 'Milk SHG/FPO income return', '=Reallocation!H7', 'x', ''),
 ('79', 'Heifer zero-revenue %', '=INDEX(Activity!$Q$%d:$Q$%d,MATCH("Satellite Heifer Rearing Unit",act_name,0))' % (A0, A1), 'pct', 'Activity'),
 ('80', 'Fisheries units zero-revenue %', '=INDEX(Activity!$Q$%d:$Q$%d,MATCH("Establishment  of Fisheries units (Individual)",act_name,0))' % (A0, A1), 'pct', 'Activity'),
 ('81', 'Estimated pending subsidy exposure of non-functional units ₹ Cr', '=Tiers!B21', 'cr', 'Tiers!B21'),
 ('82', 'Redesign quadrant subsidy ₹ Cr', f'=Portfolio!D{qr("Redesign")}', 'cr', ''),
 ('83', 'Portfolio decision-grade subsidy ₹ Cr', '=Portfolio!B6', 'cr', ''),
 ('84', 'Kashmir functional %', f'=Patterns!C{PAT["DV0"]+1}', 'pct', ''),
 ('85', 'Jammu functional %', f'=Patterns!C{PAT["DV0"]}', 'pct', ''),
 ('86', 'Sericulture functional %', f'=Portfolio!C{S0 + SECT.index("Sericulture")}', 'pct', ''),
 ('87', 'Animal Husbandry functional %', f'=Portfolio!C{S0 + SECT.index("Animal Husbandry")}', 'pct', ''),
]
for sid, lbl, f_, fmt, src in SN:
    ws.append([sid, lbl, cell(ws, f_, f_link, fmt), cell(ws, src or f_.lstrip('='), f_sub)])

# ======================= README =======================
ws = sh['README']; widths(ws, [30, 120])
L = [
 ('HADP Unit Performance Model', None, f_title),
 ('Question', 'Which HADP units deliver the most impact per rupee of subsidy, what explains the difference, and how should subsidy be re-allocated?', None),
 ('Source', 'HADP_Unit-wise_data.xlsx (dummy OTA dataset, 86,674 units). Raw fields are kept unchanged in Data!A:M, including text anomalies.', None),
 (None, None, None),
 ('Definition of performance', None, f_bold),
 ('Performance =', 'Sustained economic impact per rupee of public subsidy. A unit must first be ALIVE (functional), then it is judged on what each subsidy rupee produces.', None),
 ('Gate', 'Functional status. A non-functional unit delivers nothing on any HADP goal.', None),
 ('Metric 1 (50%)', 'Income return = annual profit ÷ sanctioned subsidy. Maps to HADP goal 1 (agri GSDP / farmer income). Profit rather than revenue: it is the value the household keeps and shows whether the unit can stand alone once subsidy stops.', None),
 ('Metric 2 (30%)', 'Employment intensity = annual person-days per ₹1 lakh of subsidy. HADP goal 2. Lower weight: self-reported, includes family labour, hard to verify.', None),
 ('Metric 3 (20%)', 'Asset productivity = annual revenue ÷ unit cost. HADP goal 3 (value chains): output pushed into the chain per rupee of total asset, incl. beneficiary share. Overlaps with income, so lowest weight.', None),
 ('Unit Performance Index', 'Each metric is converted to a 0–100 score against units of the SAME activity (peer group), using decile cut-offs on the Peers sheet with mid-rank tie handling. UPI = weighted average. A ₹500 seed kit and a ₹20 lakh polyhouse are never compared directly.', None),
 ('Two lenses', 'UNIT lens (UPI, peer-relative) decides which units need help. PORTFOLIO lens (ratio-of-sums by activity, sector, ticket size) decides where the next rupee should go.', None),
 ('Training', 'Treated as a driver to test, not as an outcome metric.', None),
 (None, None, None),
 ('Sheet guide', None, f_bold),
 ('Sheet1', 'Company output format (GDI template): candidate details in row 2, then 16 numbered output sections. Every value is a live link to the sheets below. Section 16 indexes every number on the slide.', None),
 ('Inputs', 'Weights, thresholds, caps, haircut, ticket bands. Change here; everything recalculates.', None),
 ('Slide_Numbers', 'Every number on the slide with a live link to its source cell.', None),
 ('Portfolio', 'Totals, sector, ticket size, activity quadrants, unit archetypes.', None),
 ('Patterns', 'Variance decomposition (what vs where vs who), income-vs-jobs trade-off, district, training.', None),
 ('Tiers', 'High / Mid / Low / Not scorable / Non-functional counts and the failure-mode triage with interventions.', None),
 ('Reallocation', 'Scenario 1 like-for-like swaps, Scenario 2 structural shift, Scenario 3 tranche design.', None),
 ('DQ', 'Data-quality waterfall, subsidy recorded above unit cost, OTA validation rules.', None),
 ('Activity', '121 activities: counts, money, returns, quadrant, archetype (editable), peer group.', None),
 ('Peers', 'Decile cut-offs per peer group used to score units.', None),
 ('Top_Bottom', 'Top-20 and bottom-20 units by UPI.', None),
 ('Data', 'Unit-level raw data (A:M) + all calculated flags, metrics, scores, tiers and segments (N:AK). Sorted by peer group.', None),
 (None, None, None),
 ('Conventions', 'Blue text = input. Yellow fill = key lever. Black = formula. Green = link to another sheet. ₹ Cr = ₹ crore. Money/outcome summaries use decision-grade units only.', None),
 ('Limitations', 'Dummy data. OTA profit is total unit profit, not the increment caused by subsidy (no baseline), so small-ticket input schemes look very efficient. Long-gestation assets (orchards, heifers, ponds) are young and will improve with time. Collective infrastructure creates benefits for user-farmers that OTA does not capture.', None),
]
for a, b, fnt in L:
    ws.append([cell(ws, a, fnt or f_bold) if a else None, cell(ws, b, align=wrap) if b else None])

if TEMPLATE:
    last = write_output(sh['Sheet1'], TEMPLATE, dict(
        S0=S0, S1=S1, B0=B0, B1=B1, Q0=Q0, Q1=Q1, E0=E0, E1=E1, D0=D0, D1=D1, T0=T0, T1=T1, TS0=TS0, TS1=TS1,
        A0=A0, SEGS=SEGS, SWAPS=SWAPS, REL=[t_ for _, t_ in rel], ACTS=list(act.activity), RULES=RULES, SN=SN), NF)
    print('Sheet1 output runs to row', last)
wb.save(OUT)
print('saved', OUT, dict(N=N, A0=A0, A1=A1, P0=P0, P1=P1, **PORT, **PAT))
