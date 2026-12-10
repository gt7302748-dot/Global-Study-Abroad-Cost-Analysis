import sys, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L

SRC, OUT = sys.argv[1], sys.argv[2]
raw = pd.read_csv(SRC)
N_RAW = len(raw)

# ---- consolidate conflicting duplicate records (same University+Program+Level) by averaging
key = ['University', 'Program', 'Level']
num = ['Duration_Years', 'Tuition_USD', 'Living_Cost_Index', 'Rent_USD', 'Visa_Fee_USD', 'Insurance_USD', 'Exchange_Rate']
dupcount = raw.groupby(key)[key[0]].transform('size')
agg = {c: 'first' for c in ['Country', 'City']}
agg.update({c: 'mean' for c in num})
clean = raw.groupby(key, sort=False).agg(agg).reset_index()
clean['Consolidated'] = clean.set_index(key).index.map(raw.assign(n=dupcount).groupby(key).n.first()).map(lambda n: 'Yes' if n > 1 else 'No')
clean = clean[['Country', 'City', 'University', 'Program', 'Level'] + num + ['Consolidated']]
for c in ['Tuition_USD', 'Rent_USD', 'Visa_Fee_USD', 'Insurance_USD']:
    clean[c] = clean[c].round(0)
clean['Living_Cost_Index'] = clean['Living_Cost_Index'].round(1)
clean = clean.sort_values(['Country', 'University', 'Program', 'Level']).reset_index(drop=True)
N = len(clean)

F = 'Arial'
def font(**k): return Font(name=F, **k)
HDR = PatternFill('solid', fgColor='1F3864'); SUB = PatternFill('solid', fgColor='D9E2F3')
KPI = PatternFill('solid', fgColor='EEF3FB'); INP = PatternFill('solid', fgColor='FFFF00')
thin = Side(style='thin', color='BFBFBF'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

def header(ws, row, cols, start=1):
    for i, h in enumerate(cols):
        c = ws.cell(row=row, column=start + i, value=h)
        c.font = font(bold=True, color='FFFFFF'); c.fill = HDR
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = BOX

def chartfix(ch):
    ch.roundedCorners = False
    if ch.legend is not None: ch.legend.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False

wb = Workbook()
dash = wb.active; dash.title = 'Dashboard'
cs = wb.create_sheet('Country_Summary')
cd = wb.create_sheet('Clean_Data')
dq = wb.create_sheet('Data_Quality')
rw = wb.create_sheet('Raw_Data')
asm = wb.create_sheet('Assumptions')

# ---------------- Assumptions
asm['A1'] = 'Assumptions & Sources'; asm['A1'].font = font(bold=True, size=14)
rows = [
    ('USD to INR exchange rate', 92.9, 'Approx. early-Dec 2026 interbank rate (~92.5-93.0, poundsterlinglive.com / univest.in). Edit to update all INR figures.'),
    ('Months of rent per year', 12, 'Assumes rent paid for all 12 months of each study year.'),
    ('Min. programs for country ranking', 10, 'Countries with fewer programs are excluded from Top/Bottom-10 rankings to avoid small-sample bias.'),
]
header(asm, 3, ['Assumption', 'Value', 'Note / Source'])
for i, (a, v, n) in enumerate(rows, start=4):
    asm.cell(row=i, column=1, value=a).font = font()
    c = asm.cell(row=i, column=2, value=v); c.font = font(color='0000FF'); c.fill = INP
    asm.cell(row=i, column=3, value=n).font = font(italic=True)
asm['B4'].number_format = '0.00'
asm['A9'] = 'Dataset: "Cost of International Education" (Adil Shamim, Kaggle / github.com/adilshamim8/study_abroad). All raw costs in USD.'
asm['A10'] = 'Total program cost = Tuition x Duration + Rent x 12 x Duration + Insurance x Duration + Visa fee (one-time).'
asm['A11'] = 'Yellow cells with blue text are editable inputs; everything else is formula-driven.'
for r in (9, 10, 11): asm.cell(row=r, column=1).font = font(italic=True)
asm.column_dimensions['A'].width = 36; asm.column_dimensions['B'].width = 12; asm.column_dimensions['C'].width = 95
RATE, MONTHS, MINP = 'Assumptions!$B$4', 'Assumptions!$B$5', 'Assumptions!$B$6'

# ---------------- Raw_Data (+ helper validation columns)
rcols = list(raw.columns) + ['Dup_Count', 'XR_vs_Country_Avg']
header(rw, 1, rcols)
for r, rec in enumerate(raw.itertuples(index=False), start=2):
    for c, v in enumerate(rec, start=1):
        rw.cell(row=r, column=c, value=v).font = font()
    rw.cell(row=r, column=13, value=f'=COUNTIFS($C$2:$C${N_RAW+1},C{r},$D$2:$D${N_RAW+1},D{r},$E$2:$E${N_RAW+1},E{r})').font = font()
    x = rw.cell(row=r, column=14, value=f'=L{r}/AVERAGEIFS($L$2:$L${N_RAW+1},$A$2:$A${N_RAW+1},A{r})'); x.font = font(); x.number_format = '0.00'
rw.freeze_panes = 'A2'
for i, w in enumerate([12, 14, 34, 24, 10, 10, 11, 10, 9, 9, 10, 10, 10, 12], start=1):
    rw.column_dimensions[L(i)].width = w
RE = N_RAW + 1

# ---------------- Clean_Data
ccols = list(clean.columns) + ['Annual_Living_USD', 'Total_Program_Cost_USD', 'Total_Program_Cost_INR', 'Cost_per_Year_USD', 'Tuition_Free']
header(cd, 1, ccols)
for r, rec in enumerate(clean.itertuples(index=False), start=2):
    for c, v in enumerate(rec, start=1):
        cell = cd.cell(row=r, column=c, value=v); cell.font = font()
        if c in (7, 9, 10, 11): cell.number_format = '$#,##0'
    f = {14: f'=I{r}*{MONTHS}', 15: f'=G{r}*F{r}+N{r}*F{r}+K{r}*F{r}+J{r}', 16: f'=O{r}*{RATE}',
         17: f'=O{r}/F{r}', 18: f'=IF(G{r}=0,"Yes","No")'}
    fmt = {14: '$#,##0', 15: '$#,##0', 16: '"₹"#,##,##0', 17: '$#,##0'}
    for c, v in f.items():
        cell = cd.cell(row=r, column=c, value=v); cell.font = font()
        if c in fmt: cell.number_format = fmt[c]
cd.freeze_panes = 'A2'; cd.auto_filter.ref = f'A1:R{N+1}'
for i, w in enumerate([12, 14, 34, 24, 10, 10, 11, 10, 9, 9, 10, 10, 12, 12, 14, 16, 12, 10], start=1):
    cd.column_dimensions[L(i)].width = w
E = N + 1
CTRY, LVL, TUI, RENT, ANNL, TOT, INR, PY, FREE, UNI = (f'Clean_Data!${c}$2:${c}${E}' for c in 'AEGINOPQRC')

# ---------------- Data_Quality
dq['A1'] = 'Data Quality & Validation Log'; dq['A1'].font = font(bold=True, size=14)
header(dq, 3, ['Check', 'Result', 'Action taken'])
R = f'$2:$'  # unused
checks = [
    ('Raw records received', f'=COUNTA(Raw_Data!A2:A{RE})', 'Baseline count.'),
    ('Missing / blank values (all 12 fields)', f'=COUNTBLANK(Raw_Data!A2:L{RE})', 'None found - no imputation needed.'),
    ('Records sharing University+Program+Level', f'=COUNTIF(Raw_Data!M2:M{RE},">1")', 'Same program listed twice with conflicting costs.'),
    ('Excess duplicate records removed', f'=ROUND(SUMPRODUCT((Raw_Data!M2:M{RE}>1)*(1-1/Raw_Data!M2:M{RE})),0)', 'Consolidated each pair into one record using the average of its values.'),
    ('Records with exchange rate >10% off country average', f'=SUMPRODUCT((ABS(Raw_Data!N2:N{RE}-1)>0.1)*1)', 'Flagged (e.g. Denmark 0.15 vs ~7.4 DKK/USD - likely an inverted rate). Not used in cost math, which is already in USD.'),
    ('Programs with zero tuition', f'=COUNTIF(Raw_Data!G2:G{RE},0)', 'Verified as valid: tuition-free public universities (Germany, Nordics, Greece etc.). Kept.'),
    ('Non-integer program durations', f'=SUMPRODUCT((Raw_Data!F2:F{RE}-INT(Raw_Data!F2:F{RE})>0)*1)', 'Valid (1.5 / 2.5-year programs). Kept.'),
    ('Rent outside plausible range ($100-$5,000/mo)', f'=COUNTIF(Raw_Data!I2:I{RE},"<100")+COUNTIF(Raw_Data!I2:I{RE},">5000")', 'None found.'),
    ('Clean records after validation', f'=COUNTA(Clean_Data!A2:A{E})', 'Final analysis dataset.'),
]
for i, (a, f, n) in enumerate(checks, start=4):
    dq.cell(row=i, column=1, value=a).font = font()
    c = dq.cell(row=i, column=2, value=f); c.font = font(bold=True); c.number_format = '#,##0'
    dq.cell(row=i, column=3, value=n).font = font()
    for cc in range(1, 4): dq.cell(row=i, column=cc).border = BOX
dq.column_dimensions['A'].width = 50; dq.column_dimensions['B'].width = 12; dq.column_dimensions['C'].width = 100

# ---------------- Country_Summary
tmp = clean.assign(py=(clean.Tuition_USD * clean.Duration_Years + clean.Rent_USD * 12 * clean.Duration_Years
                       + clean.Insurance_USD * clean.Duration_Years + clean.Visa_Fee_USD) / clean.Duration_Years)
order = tmp.groupby('Country').py.mean().sort_values().index.tolist()
cs['A1'] = 'Country Summary (sorted by average annual cost, cheapest first)'; cs['A1'].font = font(bold=True, size=14)
scols = ['Country', 'Programs', 'Universities', 'Avg Tuition / yr (USD)', 'Avg Rent / mo (USD)', 'Avg Annual Cost (USD)',
         'Avg Total Program Cost (USD)', 'Avg Total Program Cost (INR)', '% Tuition-Free', 'Cost Rank (1 = cheapest)', 'Annual Cost (ranked set)']
header(cs, 3, scols)
S0 = 4; SE = S0 + len(order) - 1
for i, ct in enumerate(order):
    r = S0 + i
    vals = [ct,
            f'=COUNTIF({CTRY},A{r})',
            f'=SUMPRODUCT(({CTRY}=A{r})/COUNTIFS({CTRY},{CTRY},{UNI},{UNI}))',
            f'=AVERAGEIFS({TUI},{CTRY},A{r})',
            f'=AVERAGEIFS({RENT},{CTRY},A{r})',
            f'=AVERAGEIFS({PY},{CTRY},A{r})',
            f'=AVERAGEIFS({TOT},{CTRY},A{r})',
            f'=AVERAGEIFS({INR},{CTRY},A{r})',
            f'=COUNTIFS({CTRY},A{r},{FREE},"Yes")/B{r}',
            f'=RANK(F{r},$F${S0}:$F${SE},1)',
            f'=IF(B{r}>={MINP},F{r},"")']
    fm = [None, '#,##0', '#,##0', '$#,##0', '$#,##0', '$#,##0', '$#,##0', '"₹"#,##,##0', '0.0%', '0', '$#,##0']
    for c, (v, f_) in enumerate(zip(vals, fm), start=1):
        cell = cs.cell(row=r, column=c, value=v); cell.font = font(); cell.border = BOX
        if f_: cell.number_format = f_
cs.freeze_panes = 'B4'
for i, w in enumerate([16, 10, 12, 14, 13, 14, 16, 18, 11, 12, 14], start=1):
    cs.column_dimensions[L(i)].width = w
cs.row_dimensions[3].height = 45
CS_C, CS_F, CS_K, CS_B = (f'Country_Summary!${c}${S0}:${c}${SE}' for c in 'AFKB')

# ---------------- Dashboard
d = dash
d.sheet_view.showGridLines = False
d['B1'] = 'Global Study-Abroad Cost Dashboard'; d['B1'].font = font(bold=True, size=18, color='1F3864')
d['B2'] = 'International tuition, living & total program costs across countries - all figures formula-driven from Clean_Data'
d['B2'].font = font(italic=True, color='595959')
for col, w in zip('ABCDEFGHIJKLMN', [2, 36, 18, 16, 16, 3, 26, 16, 16, 16, 3, 3, 3, 3]):
    d.column_dimensions[col].width = w

kpis = [('Programs analysed', f'=COUNTA({CTRY})', '#,##0'),
        ('Countries', f'=COUNTA({CS_C})', '#,##0'),
        ('Universities', f'=SUMPRODUCT(1/COUNTIF({UNI},{UNI}))', '#,##0'),
        ('Avg annual cost (USD)', f'=AVERAGE({PY})', '$#,##0'),
        ('Avg annual cost (INR)', f'=AVERAGE({PY})*{RATE}', '"₹"#,##,##0'),
        ('Tuition-free programs', f'=COUNTIF({FREE},"Yes")/COUNTA({FREE})', '0.0%')]
kcols = ['B', 'C', 'D', 'E', 'G', 'H']
for (lab, f, fmt), col in zip(kpis, kcols):
    a = d[f'{col}4']; a.value = lab; a.font = font(size=9, color='595959'); a.fill = KPI; a.alignment = Alignment(wrap_text=True)
    b = d[f'{col}5']; b.value = f; b.font = font(bold=True, size=14, color='1F3864'); b.fill = KPI; b.number_format = fmt
d.row_dimensions[4].height = 26; d.row_dimensions[5].height = 24

# --- Country explorer
d['B7'] = 'Country Explorer  (pick from the yellow drop-downs)'; d['B7'].font = font(bold=True, size=12, color='1F3864')
d['B8'] = 'Country'; d['C8'] = 'Germany'
d['B9'] = 'Level (Bachelor / Master / PhD / All)'; d['C9'] = 'Master'
for c in ('C8', 'C9'):
    d[c].fill = INP; d[c].font = font(bold=True, color='0000FF'); d[c].border = BOX
for c in ('B8', 'B9'): d[c].font = font()
d['D9'] = '=IF(C9="All","*",C9)'; d['D9'].font = font(color='FFFFFF')  # helper criteria
dv1 = DataValidation(type='list', formula1=f'={CS_C}', allow_blank=False); d.add_data_validation(dv1); dv1.add('C8')
dv2 = DataValidation(type='list', formula1='"Bachelor,Master,PhD,All"', allow_blank=False); d.add_data_validation(dv2); dv2.add('C9')
exp = [('Matching programs', f'=COUNTIFS({CTRY},$C$8,{LVL},$D$9)', '#,##0'),
       ('Avg tuition / yr (USD)', f'=IFERROR(AVERAGEIFS({TUI},{CTRY},$C$8,{LVL},$D$9),"n/a")', '$#,##0'),
       ('Avg rent / month (USD)', f'=IFERROR(AVERAGEIFS({RENT},{CTRY},$C$8,{LVL},$D$9),"n/a")', '$#,##0'),
       ('Avg annual cost (USD)', f'=IFERROR(AVERAGEIFS({PY},{CTRY},$C$8,{LVL},$D$9),"n/a")', '$#,##0'),
       ('Avg total program cost (USD)', f'=IFERROR(AVERAGEIFS({TOT},{CTRY},$C$8,{LVL},$D$9),"n/a")', '$#,##0'),
       ('Avg total program cost (INR)', f'=IFERROR(AVERAGEIFS({INR},{CTRY},$C$8,{LVL},$D$9),"n/a")', '"₹"#,##,##0'),
       ('Cheapest total program cost (USD)', f'=IF(C10=0,"n/a",_xlfn.MINIFS({TOT},{CTRY},$C$8,{LVL},$D$9))', '$#,##0'),
       ('Cheapest program', f'=IF(C10=0,"n/a",INDEX(Clean_Data!$C$2:$C${E},MATCH(1,INDEX((Clean_Data!$A$2:$A${E}=$C$8)*(Clean_Data!$O$2:$O${E}=C16)*ISNUMBER(SEARCH(IF($C$9="All","",$C$9),Clean_Data!$E$2:$E${E})),0),0))&" - "&INDEX(Clean_Data!$D$2:$D${E},MATCH(1,INDEX((Clean_Data!$A$2:$A${E}=$C$8)*(Clean_Data!$O$2:$O${E}=C16)*ISNUMBER(SEARCH(IF($C$9="All","",$C$9),Clean_Data!$E$2:$E${E})),0),0)))', None),
       ('vs. global average annual cost', f'=IFERROR(C13/AVERAGE({PY})-1,"n/a")', '+0.0%;-0.0%;0.0%')]
for i, (lab, f, fmt) in enumerate(exp, start=10):
    d[f'B{i}'] = lab; d[f'B{i}'].font = font(); d[f'B{i}'].border = BOX
    c = d[f'C{i}']; c.value = f; c.font = font(bold=True); c.border = BOX
    if fmt: c.number_format = fmt
d.merge_cells('C17:E17'); d['C17'].alignment = Alignment(wrap_text=True)

# --- Level comparison
d['G7'] = 'Cost by Study Level'; d['G7'].font = font(bold=True, size=12, color='1F3864')
header(d, 8, ['Level', 'Programs', 'Avg Tuition / yr', 'Avg Annual Cost'], start=7)
for i, lv in enumerate(['Bachelor', 'Master', 'PhD'], start=9):
    d[f'G{i}'] = lv
    d[f'H{i}'] = f'=COUNTIF({LVL},G{i})'
    d[f'I{i}'] = f'=AVERAGEIFS({TUI},{LVL},G{i})'
    d[f'J{i}'] = f'=AVERAGEIFS({PY},{LVL},G{i})'
    for c, fm in zip('GHIJ', [None, '#,##0', '$#,##0', '$#,##0']):
        d[f'{c}{i}'].font = font(); d[f'{c}{i}'].border = BOX
        if fm: d[f'{c}{i}'].number_format = fm

# --- Key findings (formula-driven text)
d['G13'] = 'Key Findings'; d['G13'].font = font(bold=True, size=12, color='1F3864')
d['G14'] = (f'="Most affordable destination (≥"&{MINP}&" programs): "&B22&" at $"&TEXT(C22,"#,##0")&"/yr ("&TEXT(C22/AVERAGE({PY})-1,"0%")&" vs global avg)"')
d['G15'] = (f'="Most expensive destination: "&G22&" at $"&TEXT(H22,"#,##0")&"/yr - "&TEXT(H22/C22,"0.0")&"x the cheapest"')
BIG4 = f'ISNUMBER(MATCH({CTRY},{{"USA","UK","Canada","Australia"}},0))'
d['G16'] = (f'="Big-4 (USA, UK, Canada, Australia) avg annual cost: $"&TEXT(SUMPRODUCT({BIG4}*{PY})/SUMPRODUCT({BIG4}*1),"#,##0")&" vs Germany $"&TEXT(AVERAGEIFS({PY},{CTRY},"Germany"),"#,##0")&" ("&TEXT(1-AVERAGEIFS({PY},{CTRY},"Germany")/(SUMPRODUCT({BIG4}*{PY})/SUMPRODUCT({BIG4}*1)),"0%")&" cheaper)"')
d['G17'] = (f'="Tuition = "&TEXT(SUMPRODUCT(Clean_Data!$G$2:$G${E}*Clean_Data!$F$2:$F${E})/SUM({TOT}),"0%")&" of total study cost; living + rent = "&TEXT(SUMPRODUCT(Clean_Data!$N$2:$N${E}*Clean_Data!$F$2:$F${E})/SUM({TOT}),"0%")')
d['G18'] = (f'="Masters programs cost $"&TEXT(J10,"#,##0")&"/yr on average vs $"&TEXT(J9,"#,##0")&" for Bachelors"')
for r in range(14, 19): d[f'G{r}'].font = font(size=10)

# --- Top / bottom 10 tables
d['B20'] = 'Top 10 Most Affordable Countries (avg annual cost, USD)'; d['B20'].font = font(bold=True, size=12, color='1F3864')
d['G20'] = 'Top 10 Most Expensive Countries (avg annual cost, USD)'; d['G20'].font = font(bold=True, size=12, color='1F3864')
header(d, 21, ['Country', 'Annual Cost', 'Programs'], start=2)
header(d, 21, ['Country', 'Annual Cost', 'Programs'], start=7)
for k in range(1, 11):
    r = 21 + k
    d[f'C{r}'] = f'=SMALL({CS_K},{k})'
    d[f'B{r}'] = f'=INDEX({CS_C},MATCH(C{r},{CS_K},0))'
    d[f'D{r}'] = f'=INDEX({CS_B},MATCH(C{r},{CS_K},0))'
    d[f'H{r}'] = f'=LARGE({CS_K},{k})'
    d[f'G{r}'] = f'=INDEX({CS_C},MATCH(H{r},{CS_K},0))'
    d[f'I{r}'] = f'=INDEX({CS_B},MATCH(H{r},{CS_K},0))'
    for c in 'BCDGHI':
        d[f'{c}{r}'].font = font(); d[f'{c}{r}'].border = BOX
    for c in 'CH': d[f'{c}{r}'].number_format = '$#,##0'

def bar(title, cats, vals, anchor, color):
    ch = BarChart(); ch.type = 'bar'; ch.style = 10; ch.title = title
    ch.add_data(Reference(d, min_col=vals, min_row=21, max_row=31), titles_from_data=True)
    ch.set_categories(Reference(d, min_col=cats, min_row=22, max_row=31))
    ch.y_axis.numFmt = '$#,##0'; ch.y_axis.majorGridlines = None
    ch.x_axis.scaling.orientation = 'maxMin'
    ch.legend = None; ch.height = 7.5; ch.width = 15
    ch.series[0].graphicalProperties.solidFill = color
    chartfix(ch); d.add_chart(ch, anchor)
bar('Most Affordable (USD / yr)', 2, 3, 'B34', '2E75B6')
bar('Most Expensive (USD / yr)', 7, 8, 'G34', 'C00000')

lv = BarChart(); lv.type = 'col'; lv.title = 'Avg Annual Cost by Level (USD)'
lv.add_data(Reference(d, min_col=9, max_col=10, min_row=8, max_row=11), titles_from_data=True)
lv.set_categories(Reference(d, min_col=7, min_row=9, max_row=11))
lv.y_axis.numFmt = '$#,##0'; lv.height = 7.5; lv.width = 15
chartfix(lv); d.add_chart(lv, 'B50')

wb.save(OUT)
print('raw', N_RAW, 'clean', N)
