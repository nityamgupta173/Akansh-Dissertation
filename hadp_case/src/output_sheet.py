"""Company output sheet ("Sheet1") in the format of Format_Excel_Output_.xlsx.

Rows 1-5 (GDI logo, candidate fields, reminder) and the canvas geometry (columns
A-L widths, hidden M:AA, bordered grid B7:K568, hidden rows 569-1544, no gridlines)
are copied from the company template. The analysis is laid out inside the canvas as
numbered sections; every number is a live formula into the calculation sheets.
"""
import io, math, zipfile
from copy import copy
import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.properties import PageSetupProperties

C0, C1 = 2, 11                 # canvas columns B..K
CANVAS_TOP, CANVAS_END = 7, 568
HIDE_TO = 1544
BRAND, TINT, TOTAL = '0B5394', 'CFE2F3', 'F3F3F3'


def write_output(ws, template, ctx, NF):
    tw = openpyxl.load_workbook(template)
    t = tw.worksheets[0]

    # ---------- geometry copied from the template ----------
    widths = {}
    for col in range(1, 13):
        L = CL(col)
        w = t.column_dimensions[L].width if L in t.column_dimensions and t.column_dimensions[L].customWidth else 12.63
        ws.column_dimensions[L].width = w
        widths[col] = w
    ws.column_dimensions.group('M', 'AA', hidden=True, outline_level=0)
    ws.sheet_view.showGridLines = False
    ws.sheet_format.defaultRowHeight = 15.75
    raw = zipfile.ZipFile(template).read('xl/media/image1.png')
    img = Image(io.BytesIO(raw))
    img.anchor = OneCellAnchor(_from=AnchorMarker(col=0, colOff=342900, row=0, rowOff=28575),
                               ext=XDRPositiveSize2D(1190625, 581025))
    ws.add_image(img)

    # ---------- styles: template body cell + brand header ----------
    tb = t['B7']
    border = copy(tb.border)
    white = PatternFill('solid', fgColor='FFFFFF')
    F = lambda **k: Font(name='Work Sans', size=k.pop('size', 10), **k)
    ST = {
        'body':  (F(), white, Alignment(horizontal='center', vertical='center', wrap_text=True)),
        'bodyl': (F(), white, Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1)),
        'bold':  (F(bold=True), white, Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1)),
        'total': (F(bold=True), PatternFill('solid', fgColor=TOTAL), Alignment(horizontal='center', vertical='center', wrap_text=True)),
        'totall': (F(bold=True), PatternFill('solid', fgColor=TOTAL), Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1)),
        'band':  (F(size=11, bold=True, color='FFFFFF'), PatternFill('solid', fgColor=BRAND), Alignment(horizontal='left', vertical='center', indent=1)),
        'title': (copy(t['B6'].font), PatternFill('solid', fgColor=BRAND), Alignment(horizontal='center', vertical='center')),
        'head':  (F(bold=True, color=BRAND), PatternFill('solid', fgColor=TINT), Alignment(horizontal='center', vertical='center', wrap_text=True)),
        'note':  (F(size=9, italic=True, color='595959'), white, Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1)),
        'empty': (F(), white, Alignment()),
    }

    cells, heights, merges = {}, {}, []
    state = {'r': CANVAS_TOP}

    def span_width(c, n):
        return sum(widths[c + i] for i in range(n))

    def put(r, c, n, value, style='body', fmt=None, text_len=None):
        if n > 1:
            merges.append(f'{CL(c)}{r}:{CL(c + n - 1)}{r}')
        cells[(r, c)] = (value, style, fmt)
        for i in range(1, n):
            cells[(r, c + i)] = (None, style, None)
        L = text_len if text_len is not None else (len(value) if isinstance(value, str) and not value.startswith('=') else 0)
        if L:
            fsz = 9 if style == 'note' else 10
            per_line = max(1, span_width(c, n) * (1.05 if fsz == 10 else 1.2) - 2)
            lines = math.ceil(L / per_line)
            heights[r] = max(heights.get(r, 15.75), 13.2 * lines + 4)

    def row(items, style='body', min_h=None):
        """items: list of (value, span[, fmt[, style[, text_len]]]); spans must total 10."""
        r = state['r']; c = C0
        assert sum(it[1] for it in items) == 10, (r, items)
        for it in items:
            v, n = it[0], it[1]
            fmt = it[2] if len(it) > 2 else None
            st = it[3] if len(it) > 3 and it[3] else style
            tl = it[4] if len(it) > 4 else None
            put(r, c, n, v, st, fmt, tl)
            c += n
        if min_h:
            heights[r] = max(heights.get(r, 15.75), min_h)
        state['r'] += 1

    def section(title, note=None):
        if state['r'] > CANVAS_TOP:
            state['r'] += 1                                  # blank bordered spacer row
        row([(title, 10, None, 'band')], min_h=21)
        if note:
            row([(note, 10, None, 'note')])

    def head(items):
        row([(h, n) for h, n in items], style='head', min_h=30)

    # ---------- row 6 title band ----------
    cells[(6, C0)] = ('HADP Unit Performance – Excel output', 'title', None)
    for c in range(C0 + 1, C1 + 1):
        cells[(6, c)] = (None, 'title', None)
    merges.append('B6:K6')
    heights[6] = 22
    row([('Every value below is a live formula linked to the calculation sheets that follow (Inputs → Data → Activity / Peers → Portfolio, Patterns, Tiers, '
          'Reallocation, DQ). Change weights or thresholds on the Inputs sheet and this output recalculates. Base for money and outcome metrics: functional units that '
          'pass all OTA logic checks ("decision-grade").', 10, None, 'note')])

    P = ctx
    pct, x, d1, cr, i_ = 'pct', 'x', 'd1', 'cr', 'int'

    # 1. Definition
    section('1. What “performance” means – metric framework and rationale for prioritisation')
    head([('Component', 1), ('Definition / formula', 3), ('Weight', 1), ('HADP objective served', 2), ('Why this metric, and why this weight', 3)])
    defs = [
        ('Gate', 'Unit is functional (Functional Status = "Unit Functional")', 'Pass / fail', 'Precondition for every objective',
         'A non-functional unit delivers nothing on income, jobs or value chains, so it is reported separately rather than averaged in.'),
        ('Income return', 'Annual profit ÷ sanctioned subsidy (₹ profit per ₹ of subsidy)', '=Inputs!B5', 'Agri GSDP share; farmer income',
         'Highest weight: profit is the value the household keeps and shows whether the unit can stand alone once subsidy ends. Revenue would overstate value added.'),
        ('Jobs intensity', 'Annual person-days ÷ subsidy × 1,00,000 (person-days per ₹1 lakh)', '=Inputs!B6', 'Employment generation',
         'Second programme objective. Lower weight because OTA person-days are self-reported and include family labour. Weakly correlated with income (section 8), so it adds independent information.'),
        ('Asset productivity', 'Annual revenue ÷ unit cost (₹ output per ₹ of total asset)', '=Inputs!B7', 'Value-chain strengthening',
         'Output pushed into the value chain per rupee of the whole asset, including the beneficiary\'s share. Partly overlaps income, hence the lowest weight.'),
        ('Unit Performance Index (UPI)', 'Each metric scored 0–100 against units of the SAME activity (peer percentile), then weighted', '=SUM(Inputs!B5:B7)', 'All three',
         '=\"Peer benchmarking stops a ₹500 seed kit being ranked against a ₹20 lakh polyhouse. High performer: UPI ≥ \"&Inputs!B13&\"; low performer: UPI < \"&Inputs!B14&\".\"'),
        ('LMS training', 'Online LMS training completed (Yes / No)', 'Not scored', 'Driver, not outcome',
         'Training is an input. It is tested as an explanatory factor (section 10), not counted as performance.'),
    ]
    for comp, dfn, w, obj, why in defs:
        row([(comp, 1, None, 'bold'), (dfn, 3, None, 'bodyl'), (w, 1, pct if str(w).startswith('=') else None), (obj, 2),
             (why, 3, None, 'bodyl', 150 if why.startswith('=') else None)])

    # 2. Data quality
    section('2. Data quality – how much of the OTA data is decision-grade?')
    head([('Step', 3), ('Units', 1), ('% of functional', 1), ('Check applied', 5)])
    dq = [('All units in OTA', 5, ''), ('less: Non-functional', 6, 'Functional Status ≠ "Unit Functional"'),
          ('Functional units', 7, ''),
          ('less: Missing performance data', 8, 'Revenue, profit or person-days blank / non-numeric'),
          ('less: Subsidy / unit cost not captured', 9, 'Blank, zero or text (e.g. "1.75.500"); includes in-kind support not valued in ₹'),
          ('less: Subsidy > unit cost', 10, 'Subsidy is linked to the benchmark unit cost, so it cannot exceed it'),
          ('less: Profit > revenue', 11, 'Accounting impossibility'),
          ('less: Person-days outlier', 12, 'More than the person-days cap on Inputs (10 FTE)'),
          ('Decision-grade units', 13, 'Basis for all money and outcome metrics')]
    for lbl, rr, chk in dq:
        tot = rr in (7, 13)
        st = 'total' if tot else 'body'
        row([(lbl, 3, None, 'totall' if tot else 'bodyl'), (f'=DQ!B{rr}', 1, i_, st),
             ((f'=DQ!C{rr}' if rr >= 7 else '–'), 1, pct, st), (chk, 5, None, 'totall' if tot else 'bodyl')])
    head([('Subsidy recorded above the benchmark unit cost', 3), ('Value', 1), ('', 1), ('Note', 5)])
    for lbl, rr, fmt, note in [('Functional units with subsidy > unit cost', 17, i_, 'Any functional unit, whatever its other checks'),
                               ('Amount recorded above unit cost (₹ Cr)', 18, cr, 'Data-entry error or over-sanction – both need an audit trail'),
                               ('Total subsidy recorded for functional units (₹ Cr)', 19, cr, ''),
                               ('Above-benchmark amount as % of recorded subsidy', 20, pct, '')]:
        row([(lbl, 3, None, 'bodyl'), (f'=DQ!B{rr}', 1, fmt), ('', 1), (note, 5, None, 'bodyl')])

    # 3. Portfolio totals
    section('3. Portfolio totals – the yardsticks every activity is compared against')
    head([('Metric', 3), ('Value', 2), ('Unit', 1), ('How to read it', 4)])
    tots = [('Decision-grade units', 5, i_, 'units', 'Units scored on all three metrics'),
            ('Sanctioned subsidy', 6, cr, '₹ Cr', ''),
            ('Annual revenue', 7, cr, '₹ Cr', ''),
            ('Annual profit', 8, cr, '₹ Cr', ''),
            ('Annual person-days', 9, cr, 'lakh', ''),
            ('Income return (profit ÷ subsidy)', 10, x, '₹ per ₹', 'Portfolio average – the income yardstick'),
            ('Person-days per ₹1 lakh subsidy', 11, d1, 'person-days', 'Portfolio average – the jobs yardstick')]
    for lbl, rr, fmt, u, rd in tots:
        row([(lbl, 3, None, 'bodyl'), (f'=Portfolio!B{rr}', 2, fmt), (u, 1), (rd, 4, None, 'bodyl')])

    # 4. Sector
    section('4. Performance by sector')
    head([('Sector', 1), ('Units', 1), ('Functional %', 1), ('Decision-grade units', 1), ('Subsidy ₹ Cr', 1), ('Share of subsidy', 1),
          ('Profit ₹ Cr', 1), ('Income return', 1), ('Person-days per ₹1L', 1), ('Zero-revenue % (functional)', 1)])
    for rr in range(P['S0'], P['S1'] + 1):
        row([(f'=Portfolio!A{rr}', 1, None, 'bodyl', 14), (f'=Portfolio!B{rr}', 1, i_), (f'=Portfolio!C{rr}', 1, pct), (f'=Portfolio!D{rr}', 1, i_),
             (f'=Portfolio!F{rr}', 1, cr), (f'=Portfolio!G{rr}', 1, pct), (f'=Portfolio!H{rr}', 1, cr), (f'=Portfolio!I{rr}', 1, x),
             (f'=Portfolio!J{rr}', 1, d1), (f'=Portfolio!K{rr}', 1, pct)])
    tr = P['S1'] + 1
    row([('Total', 1, None, 'totall'), (f'=Portfolio!B{tr}', 1, i_), (f'=Portfolio!C{tr}', 1, pct), (f'=Portfolio!D{tr}', 1, i_),
         (f'=Portfolio!F{tr}', 1, cr), (f'=Portfolio!G{tr}', 1, pct), (f'=Portfolio!H{tr}', 1, cr), ('=Portfolio!B10', 1, x),
         ('=Portfolio!B11', 1, d1), ('=COUNTIFS(d_func,1,d_rev,0)/COUNTIFS(d_func,1,d_rev,"<>")', 1, pct)], style='total')

    # 5. Ticket size
    section('5. Performance by ticket size – bigger tickets earn less per rupee')
    head([('Ticket band (subsidy per unit)', 1), ('Decision-grade units', 1), ('Subsidy ₹ Cr', 1), ('Share of subsidy', 1), ('Share of profit', 1),
          ('Share of person-days', 1), ('Income return', 1), ('Person-days per ₹1L', 1), ('Zero-revenue %', 1), ('Payback (years)', 1)])
    for rr in range(P['B0'], P['B1'] + 1):
        row([(f'=Portfolio!A{rr}', 1, None, 'bold', 12), (f'=Portfolio!B{rr}', 1, i_), (f'=Portfolio!C{rr}', 1, cr), (f'=Portfolio!D{rr}', 1, pct),
             (f'=Portfolio!F{rr}', 1, pct), (f'=Portfolio!H{rr}', 1, pct), (f'=Portfolio!I{rr}', 1, x), (f'=Portfolio!J{rr}', 1, d1),
             (f'=Portfolio!K{rr}', 1, pct), (f'=Portfolio!L{rr}', 1, d1)])

    # 6. Quadrants
    section('6. Activity quadrants – income and jobs per rupee vs the portfolio average (section 3)')
    head([('Quadrant', 1), ('Definition', 2), ('# activities', 1), ('Decision-grade units', 1), ('Subsidy ₹ Cr', 1), ('Share of subsidy', 1),
          ('Share of profit', 1), ('Share of person-days', 1), ('Income return', 1)])
    qd = ['Above average on income AND jobs – scale up', 'Income above average, jobs below', 'Jobs above average, income below',
          'Below average on BOTH – redesign or swap', 'Fewer than 30 decision-grade units – not classified']
    for j, rr in enumerate(range(P['Q0'], P['Q1'] + 1)):
        row([(f'=Portfolio!A{rr}', 1, None, 'bold', 14), (qd[j], 2, None, 'bodyl'), (f'=Portfolio!B{rr}', 1, i_), (f'=Portfolio!C{rr}', 1, i_),
             (f'=Portfolio!D{rr}', 1, cr), (f'=Portfolio!E{rr}', 1, pct), (f'=Portfolio!G{rr}', 1, pct), (f'=Portfolio!I{rr}', 1, pct),
             (f'=Portfolio!J{rr}', 1, x)])

    # 7. Archetypes
    section('7. Unit archetypes – each type fails differently, so one KPI does not fit all')
    head([('Archetype', 2), ('Units', 1), ('Non-functional %', 1), ('Zero-revenue % (functional)', 1), ('Decision-grade units', 1),
          ('Income return', 1), ('Person-days per ₹1L', 1), ('What performance should mean', 2)])
    for rr in range(P['E0'], P['E1'] + 1):
        row([(f'=Portfolio!A{rr}', 2, None, 'bold', 26), (f'=Portfolio!B{rr}', 1, i_), (f'=Portfolio!C{rr}', 1, pct), (f'=Portfolio!D{rr}', 1, pct),
             (f'=Portfolio!E{rr}', 1, i_), (f'=Portfolio!G{rr}', 1, x), (f'=Portfolio!H{rr}', 1, d1), (f'=Portfolio!I{rr}', 2, None, 'bodyl', 62)])

    # 8. Drivers + trade-off
    section('8. What drives performance – variance explained, and the income-vs-jobs trade-off')
    head([('Driver', 3), ('Groups', 1), ('Share of variance in income return explained (η²)', 2), ('Reading', 4)])
    for rr in range(5, 10):
        row([(f'=Patterns!A{rr}', 3, None, 'bodyl', 30), (f'=Patterns!B{rr}', 1, i_), (f'=Patterns!C{rr}', 2, pct), (f'=Patterns!D{rr}', 4, None, 'bodyl', 50)])
    head([('Trade-off test', 6), ('Value', 1), ('Reading', 3)])
    for rr, fmt, rd in [(12, 'd2', 'Weak link: units that earn more do not necessarily employ more, so the weights matter'),
                        (13, pct, 'Ranking is robust to prioritising jobs over income'),
                        (14, pct, 'Low performers are equally stable')]:
        row([(f'=Patterns!A{rr}', 6, None, 'bodyl', 60), (f'=Patterns!B{rr}', 1, fmt), (rd, 3, None, 'bodyl')])

    # 9. Districts
    section('9. District view – mix-adjusted, since every unit is benchmarked within its own activity')
    head([('District', 1), ('Division', 1), ('Units', 1), ('Functional %', 1), ('Decision-grade % (functional)', 1), ('Avg UPI', 1),
          ('High %', 1), ('Low %', 1), ('Zero-revenue % (functional)', 1), ('Decision-grade units', 1)])
    for rr in range(P['D0'], P['D1'] + 1):
        row([(f'=Patterns!A{rr}', 1, None, 'bodyl', 10), (f'=Patterns!B{rr}', 1), (f'=Patterns!C{rr}', 1, i_), (f'=Patterns!D{rr}', 1, pct),
             (f'=Patterns!E{rr}', 1, pct), (f'=Patterns!F{rr}', 1, 'sc'), (f'=Patterns!G{rr}', 1, pct), (f'=Patterns!H{rr}', 1, pct),
             (f'=Patterns!I{rr}', 1, pct), (f'=Patterns!J{rr}', 1, i_)])
    rr = P['D1'] + 1
    row([('Range (max − min)', 3, None, 'totall'), (f'=Patterns!D{rr}', 1, pct), (f'=Patterns!E{rr}', 1, pct), (f'=Patterns!F{rr}', 1, 'sc'),
         (f'=Patterns!G{rr}', 1, pct), (f'=Patterns!H{rr}', 1, pct), ('', 2)], style='total')

    # 10. Training
    section('10. LMS training – does it move performance?')
    head([('Training status', 2), ('Units', 1), ('Functional %', 1), ('Avg UPI', 1), ('Decision-grade units', 1), ('High %', 1), ('Low %', 1),
          ('Zero-revenue % (functional)', 2)])
    for rr in range(P['T0'], P['T1'] + 1):
        row([(f'=Patterns!A{rr}', 2, None, 'bold', 12), (f'=Patterns!B{rr}', 1, i_), (f'=Patterns!C{rr}', 1, pct), (f'=Patterns!D{rr}', 1, 'sc'),
             (f'=Patterns!E{rr}', 1, i_), (f'=Patterns!F{rr}', 1, pct), (f'=Patterns!G{rr}', 1, pct), (f'=Patterns!H{rr}', 2, pct)])
    rr = P['T1'] + 1
    row([('Trained minus untrained', 3, None, 'totall'), (f'=Patterns!C{rr}', 1, 'pp'), (f'=Patterns!D{rr}', 1, '+0.0;-0.0'), ('', 5)], style='total')
    head([('Sector', 2), ('Functional % – trained', 2), ('Functional % – not trained', 2), ('Survival gap (pp)', 2), ('Units with status recorded', 2)])
    for rr in range(P['TS0'], P['TS1'] + 1):
        row([(f'=Patterns!A{rr}', 2, None, 'bodyl', 16), (f'=Patterns!B{rr}', 2, pct), (f'=Patterns!C{rr}', 2, pct), (f'=Patterns!D{rr}', 2, 'pp'),
             (f'=Patterns!E{rr}', 2, i_)])

    # 11. Tiers and segments
    section('11. High and low performers – tiers and failure-mode triage')
    head([('Performance tier', 3), ('Units', 2), ('% of all units', 2), ('% of scored units', 3)])
    for rr in range(5, 10):
        row([(f'=Tiers!A{rr}', 3, None, 'bold', 20), (f'=Tiers!B{rr}', 2, i_), (f'=Tiers!C{rr}', 2, pct), (f'=Tiers!D{rr}', 3, pct)])
    row([('Total', 3, None, 'totall'), ('=Tiers!B10', 2, i_), ('=Tiers!C10', 2, pct), ('', 3)], style='total')
    head([('Action segment', 2), ('Units', 1), ('% of all units', 1), ('Diagnosis', 3), ('Intervention', 3)])
    for j, (sg, dg, iv) in enumerate(P['SEGS']):
        rr = 13 + j
        row([(f'=Tiers!A{rr}', 2, None, 'bold', len(sg)), (f'=Tiers!B{rr}', 1, i_), (f'=Tiers!C{rr}', 1, pct),
             (f'=Tiers!F{rr}', 3, None, 'bodyl', len(dg)), (f'=Tiers!G{rr}', 3, None, 'bodyl', len(iv))])
    row([('Total', 2, None, 'totall'), ('=Tiers!B19', 1, i_), ('=Tiers!C19', 1, pct), ('', 6)], style='total')
    row([('Estimated pending subsidy exposure of non-functional units (₹ Cr) – units × average subsidy of their activity', 6, None, 'bodyl'),
         ('=Tiers!B21', 1, cr), ('', 3)])

    # 12. Reallocation
    section('12. Subsidy re-allocation – same budget, more impact (recipient returns cut by the haircut on Inputs)')
    row([('Scenario 1 – no-regret, like-for-like swaps within the same value chain', 10, None, 'bold')])
    head([('#', 1), ('From (reduce)', 2), ('To (expand)', 2), ('% of From budget shifted', 1), ('₹ Cr shifted', 1), ('Δ annual profit ₹ Cr', 1),
          ('Δ annual person-days', 1), ('Income multiple (To ÷ From)', 1)])
    for j, (fr, to, _) in enumerate(P['SWAPS']):
        rr = 6 + j
        row([(j + 1, 1), (f'=Reallocation!B{rr}', 2, None, 'bodyl', len(fr)), (f'=Reallocation!C{rr}', 2, None, 'bodyl', len(to)),
             (f'=Reallocation!D{rr}', 1, pct), (f'=Reallocation!J{rr}', 1, cr), (f'=Reallocation!K{rr}', 1, cr),
             (f'=Reallocation!L{rr}', 1, i_), (f'=Reallocation!M{rr}', 1, d1)])
    row([('Total – Scenario 1', 5, None, 'totall'), ('', 1), ('=Reallocation!J9', 1, cr), ('=Reallocation!K9', 1, cr), ('=Reallocation!L9', 1, i_), ('', 1)], style='total')
    row([('As % of portfolio (budget shifted / profit / person-days)', 6, None, 'totall'), ('=Reallocation!J10', 1, pct), ('=Reallocation!K10', 1, pct),
         ('=Reallocation!L10', 1, pct), ('', 1)], style='total')
    head([('#', 1), ('Swap', 4), ('From income return', 1), ('To income return', 1), ('From person-days per ₹1L', 1), ('To person-days per ₹1L', 1),
          ('Jobs multiple (To ÷ From)', 1)])
    lbls = ['Hi-tech → low-cost polyhouses', 'Satellite heifer units → milk SHGs / FPOs', 'Commercial sheep/goat farms → Common Facilitation Centres']
    for j in range(3):
        rr = 6 + j
        row([(j + 1, 1), (lbls[j], 4, None, 'bodyl'), (f'=Reallocation!F{rr}', 1, x), (f'=Reallocation!H{rr}', 1, x),
             (f'=Reallocation!G{rr}', 1, d1), (f'=Reallocation!I{rr}', 1, d1), (f'=Reallocation!N{rr}', 1, d1)])
    row([('Scenario 2 – structural: shift part of the "Redesign" quadrant to asset-building "Scale" activities', 10, None, 'bold')])
    head([('Pool', 4), ('% shifted', 1), ('Budget ₹ Cr', 1), ('Income return', 1), ('Person-days per ₹1L', 1), ('Note', 2)])
    row([('From: all "Redesign" activities', 4, None, 'bodyl'), ('=Reallocation!D14', 1, pct), ('=Reallocation!E14', 1, cr), ('=Reallocation!F14', 1, x),
         ('=Reallocation!G14', 1, d1), ('Lever on Reallocation!D14', 2, None, 'bodyl')])
    row([('To: "Scale" activities that build an asset (seasonal inputs excluded)', 4, None, 'bodyl'), ('–', 1), ('=Reallocation!E15', 1, cr),
         ('=Reallocation!F15', 1, x), ('=Reallocation!G15', 1, d1), ('Seasonal-input profit is hard to attribute to subsidy', 2, None, 'bodyl')])
    head([('Scenario 2 result', 4), ('₹ Cr shifted', 1), ('Share of budget', 1), ('Δ profit ₹ Cr', 1), ('Δ profit %', 1), ('Δ person-days', 1), ('Δ person-days %', 1)])
    row([('Impact at the same total budget', 4, None, 'totall'), ('=Reallocation!E17', 1, cr), ('=Reallocation!E18', 1, pct), ('=Reallocation!F17', 1, cr),
         ('=Reallocation!F18', 1, pct), ('=Reallocation!G17', 1, i_), ('=Reallocation!G18', 1, pct)], style='total')
    row([('Scenario 3 – performance-linked release for big tickets (protects money; does not change the mix)', 10, None, 'bold')])
    head([('Ticket band', 2), ('Proposed release schedule', 5), ('Share of subsidy', 1), ('Zero-revenue %', 1), ('Payback (years)', 1)])
    for j, txt in enumerate(P['REL']):
        rr = 22 + j
        row([(f'=Reallocation!B{rr}', 2, None, 'bold', 12), (f'=Reallocation!C{rr}', 5, None, 'bodyl', len(txt)), (f'=Reallocation!D{rr}', 1, pct),
             (f'=Reallocation!E{rr}', 1, pct), (f'=Reallocation!F{rr}', 1, d1)])

    # 13. Activity scorecard
    section('13. Activity scorecard – all 121 activities (money and outcomes from decision-grade units)')
    head([('Activity', 3), ('Sector', 1), ('Non-functional %', 1), ('Decision-grade units', 1), ('Subsidy ₹ Cr', 1), ('Income return', 1),
          ('Person-days per ₹1L', 1), ('Quadrant', 1)])
    for j, aname in enumerate(P['ACTS']):
        rr = P['A0'] + j
        row([(f'=Activity!A{rr}', 3, None, 'bodyl', len(aname)), (f'=Activity!B{rr}', 1, None, None, 16), (f'=Activity!F{rr}', 1, pct),
             (f'=Activity!G{rr}', 1, i_), (f'=Activity!J{rr}/10^7', 1, cr), (f'=Activity!N{rr}', 1, x), (f'=Activity!O{rr}', 1, d1),
             (f'=Activity!S{rr}', 1, None, None, 14)])

    # 14. Top / bottom units
    section('14. Top-20 and bottom-20 units by Unit Performance Index')
    for lbl, r0 in [('Top 20 – highest UPI', 5), ('Bottom 20 – lowest UPI', 28)]:
        row([(lbl, 10, None, 'bold')])
        head([('Rank', 1), ('Unit No', 1), ('Activity', 3), ('District', 1), ('Subsidy ₹', 1), ('Profit ₹', 1), ('Person-days', 1), ('UPI', 1)])
        for k in range(20):
            rr = r0 + k
            row([(f'=Top_Bottom!A{rr}', 1, i_), (f'=Top_Bottom!B{rr}', 1, '0'), (f'=Top_Bottom!C{rr}', 3, None, 'bodyl', 70),
                 (f'=Top_Bottom!D{rr}', 1, None, None, 10), (f'=Top_Bottom!E{rr}', 1, 'rs'), (f'=Top_Bottom!F{rr}', 1, 'rs'),
                 (f'=Top_Bottom!H{rr}', 1, i_), (f'=Top_Bottom!K{rr}', 1, 'sc')])

    # 15. OTA rules
    section('15. OTA validation rules to switch on – prerequisite for performance-linked release')
    head([('Rule', 5), ('Why', 5)])
    for j, (rule, why) in enumerate(P['RULES']):
        rr = 32 + j
        row([(f'=DQ!A{rr}', 5, None, 'bodyl', len(rule)), (f'=DQ!D{rr}', 5, None, 'bodyl', len(why))])

    # 16. Slide figure index
    section('16. Slide figure index – every number on the one-page slide, linked to its calculation')
    head([('ID', 1), ('Slide element', 5), ('Value', 2), ('Calculated in', 2)])
    for j, (sid, lbl, f_, fmt, src) in enumerate(P['SN']):
        rr = 4 + j
        row([(f'=Slide_Numbers!A{rr}', 1), (f'=Slide_Numbers!B{rr}', 5, None, 'bodyl', len(lbl)), (f'=Slide_Numbers!C{rr}', 2, fmt),
             (f'=Slide_Numbers!D{rr}', 2, None, None, len(src or f_))])

    last = state['r'] - 1
    assert last <= CANVAS_END, f'output runs to row {last}, beyond the template canvas ({CANVAS_END})'

    # ---------- print setup: landscape, one page wide, filled area only ----------
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_area = f'A1:L{last}'

    # ---------- emit rows 1..HIDE_TO in order ----------
    for rr, h in heights.items():
        ws.row_dimensions[rr].height = h
    ws.row_dimensions[5].height = t.row_dimensions[5].height
    for rr in range(CANVAS_END + 1, HIDE_TO + 1):
        ws.row_dimensions[rr].hidden = True
    for m in merges:
        ws.merged_cells.add(m)

    def styled(value, style, fmt):
        c = WriteOnlyCell(ws, value=value)
        f, fill, al = ST[style]
        c.font, c.fill, c.alignment, c.border = f, fill, al, border
        if fmt:
            c.number_format = NF.get(fmt, fmt)
        return c

    for rr in range(1, HIDE_TO + 1):
        out = []
        if 2 <= rr <= 5:                       # template header block, copied cell by cell
            for col in range(1, 28):
                tc = t.cell(rr, col)
                if not tc.has_style and tc.value is None:
                    out.append(None); continue
                c = WriteOnlyCell(ws, value=tc.value)
                c.font, c.fill, c.border = copy(tc.font), copy(tc.fill), copy(tc.border)
                c.alignment, c.number_format, c.protection = copy(tc.alignment), tc.number_format, copy(tc.protection)
                out.append(c)
        elif rr == 6 or CANVAS_TOP <= rr <= CANVAS_END:
            out.append(None)
            for col in range(C0, C1 + 1):
                v, st, fmt = cells.get((rr, col), (None, 'empty', None))
                out.append(styled(v, st, fmt))
        ws.append(out)
    return last
