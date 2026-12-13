"""Build IT Services Rate-Card Benchmark & Bid Evaluation (TCO) model."""
import sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

CLEAN, OUT = sys.argv[1], sys.argv[2]
df = pd.read_csv(CLEAN)
df["key"] = df["role"] + " | " + df["band"]

# ---------------- styles ----------------
F = "Arial"
f_base = Font(name=F, size=10)
f_in = Font(name=F, size=10, color="0000FF")
f_link = Font(name=F, size=10, color="008000")
f_b = Font(name=F, size=10, bold=True)
f_h = Font(name=F, size=10, bold=True, color="FFFFFF")
f_title = Font(name=F, size=14, bold=True, color="1F3A5A")
f_sub = Font(name=F, size=10, italic=True, color="666666")
fill_h = PatternFill("solid", fgColor="1F3A5A")
fill_sec = PatternFill("solid", fgColor="D9E1F2")
fill_y = PatternFill("solid", fgColor="FFFF00")
fill_tot = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
USD = '$#,##0;($#,##0);"-"'
USD2 = '$#,##0.00;($#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'

wb = Workbook()

def setw(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[L(i)].width = w

def put(ws, ref, v, font=f_base, fmt=None, fill=None, bold=False, align=None, border=False):
    c = ws[ref]
    c.value = v
    c.font = Font(name=F, size=font.size, bold=bold or font.bold, italic=font.italic, color=font.color)
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if align: c.alignment = align
    if border: c.border = box
    return c

def header(ws, row, col, labels):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=t)
        c.font = f_h; c.fill = fill_h; c.border = box
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def title(ws, t, sub):
    put(ws, "A1", t, f_title)
    put(ws, "A2", sub, f_sub)

# ================= Assumptions =================
wa = wb.active
wa.title = "Assumptions"
title(wa, "Assumptions & Deal Scope", "Blue = input you can change  |  Yellow = key assumption  |  Black = formula")
setw(wa, [44, 18, 14, 12, 70])
header(wa, 4, 1, ["Assumption", "Value", "", "", "Basis / source"])
A = {}
rows = [
    ("hours", "Billable hours per FTE per year", 1880, NUM, "Assumption: common outsourcing convention (~8 hrs x ~235 working days)."),
    ("ratio", "Offshore-to-onshore rate ratio (benchmark)", 0.30, PCT, "Assumption, NOT from GSA data: India offshore rates priced at ~30% of US onshore. Replace with market data."),
    ("tmix", "Target offshore mix (benchmark)", 0.75, PCT, "Assumption: typical target for application development & maintenance (ADM) work."),
    ("cola", "Max acceptable annual rate escalation (COLA)", 0.03, PCT, "Assumption: negotiation ceiling for annual rate increases."),
    ("tprod", "Target annual productivity (FTE reduction, Yr 2-3)", 0.05, PCT, "Assumption: common productivity commitment in multi-year ADM deals."),
    ("bfee", "Benchmark one-time transition cost ($)", 150000, USD, "Assumption: fair one-time knowledge-transfer cost for a 15-FTE scope."),
    ("cw", "Weight: cost", 0.60, PCT, "Evaluation weighting (assumption). Cost + quality must equal 100%."),
    ("qw", "Weight: quality", 0.40, PCT, "Evaluation weighting (assumption)."),
]
r = 5
for k, lab, v, fmt, note in rows:
    put(wa, f"A{r}", lab, border=True)
    put(wa, f"B{r}", v, f_in, fmt, fill_y, border=True)
    put(wa, f"E{r}", note, f_sub)
    A[k] = f"Assumptions!$B${r}"
    r += 1
put(wa, f"A{r}", "Check: weights sum to 100%", border=True)
put(wa, f"B{r}", f"=IF(ABS(B{r-2}+B{r-1}-1)<0.0001,\"OK\",\"CHECK\")", border=True)
r += 2
put(wa, f"A{r}", "Deal term", f_b); put(wa, f"B{r}", "3 years (Yr 1-3)", f_base)
put(wa, f"E{r}", "Model is built for a fixed 3-year term.", f_sub)
r += 2
team_hdr = r
put(wa, f"A{r}", "Baseline team (scope to be outsourced): Application Development & Maintenance", f_b)
r += 1
header(wa, r, 1, ["Role", "Experience band", "Lookup key", "FTEs (Yr 1)", "Note"])
team = [("Project Manager", "Senior (8+ yrs)", 1), ("Business Analyst", "Mid (4-7 yrs)", 2),
        ("Software Developer", "Mid (4-7 yrs)", 6), ("Software Developer", "Senior (8+ yrs)", 2),
        ("QA / Test Analyst", "Mid (4-7 yrs)", 3), ("Database Administrator", "Mid (4-7 yrs)", 1)]
TEAM0 = r + 1
for i, (role, band, fte) in enumerate(team):
    rr = TEAM0 + i
    put(wa, f"A{rr}", role, f_in, border=True)
    put(wa, f"B{rr}", band, f_in, border=True)
    put(wa, f"C{rr}", f'=A{rr}&" | "&B{rr}', border=True)
    put(wa, f"D{rr}", fte, f_in, NUM1, border=True)
TEAM1 = TEAM0 + len(team) - 1
put(wa, f"A{TEAM1+1}", "Total FTEs", f_b, fill=fill_tot, border=True)
put(wa, f"D{TEAM1+1}", f"=SUM(D{TEAM0}:D{TEAM1})", f_b, NUM1, fill_tot, border=True)
put(wa, f"E{TEAM0}", "Illustrative scope (assumption). Change roles/bands/FTEs; bands must match Rate_Benchmark.", f_sub)
NT = len(team)

# ================= Rate_Data =================
wd = wb.create_sheet("Rate_Data")
title(wd, "Raw rate data: US GSA CALC ceiling rates (IT labor categories)",
      "Source: U.S. General Services Administration, CALC+ API (api.gsa.gov/acquisition/calc/v3), pulled 13 Dec 2026. Filtered: no security clearance, $20-$350/hr, de-duplicated.")
cols = ["Lookup key", "Role", "Experience band", "Labor category (as listed)", "Vendor", "Min yrs experience",
        "Education", "Worksite", "Business size", "Schedule", "SIN", "Contract end", "Hourly ceiling rate ($)", "Record ID"]
header(wd, 4, 1, cols)
setw(wd, [34, 22, 16, 40, 34, 10, 12, 18, 9, 9, 9, 12, 12, 12])
D0 = 5
for i, rec in enumerate(df.itertuples(index=False)):
    rr = D0 + i
    vals = [rec.key, rec.role, rec.band, rec.labor_category, rec.vendor_name, rec.min_years_experience,
            rec.education_level, rec.worksite, rec.business_size, rec.schedule, rec.sin, rec.contract_end,
            float(rec.current_price), int(rec.id)]
    for j, v in enumerate(vals, 1):
        c = wd.cell(row=rr, column=j, value=(None if (isinstance(v, float) and pd.isna(v)) else v))
        c.font = f_base
    wd.cell(row=rr, column=13).number_format = USD2
D1 = D0 + len(df) - 1
wd.freeze_panes = "A5"

# ================= Rate_Benchmark =================
wbm = wb.create_sheet("Rate_Benchmark")
title(wbm, "Rate-card benchmark: hourly rates by role and experience band",
      "Onshore = GSA CALC percentiles (US). Offshore = onshore x offshore ratio assumption. P25 = aggressive, P50 = fair market, P75 = premium.")
setw(wbm, [34, 22, 16, 10, 10, 12, 12, 12, 12, 12, 12])
header(wbm, 4, 1, ["Lookup key", "Role", "Experience band", "First row", "Records (n)",
                   "Onshore P25 ($/hr)", "Onshore P50 ($/hr)", "Onshore P75 ($/hr)",
                   "Offshore P25 ($/hr)", "Offshore P50 ($/hr)", "Offshore P75 ($/hr)"])
keys = df[["role", "band", "key"]].drop_duplicates().values.tolist()
B0 = 5
rng = lambda col, r: f"INDEX(Rate_Data!${col}${D0}:${col}${D1},$D{r}):INDEX(Rate_Data!${col}${D0}:${col}${D1},$D{r}+$E{r}-1)"
for i, (role, band, key) in enumerate(keys):
    rr = B0 + i
    put(wbm, f"A{rr}", f'=B{rr}&" | "&C{rr}', border=True)
    put(wbm, f"B{rr}", role, border=True)
    put(wbm, f"C{rr}", band, border=True)
    put(wbm, f"D{rr}", f"=MATCH(A{rr},Rate_Data!$A${D0}:$A${D1},0)", f_link, NUM, border=True)
    put(wbm, f"E{rr}", f"=COUNTIF(Rate_Data!$A${D0}:$A${D1},A{rr})", f_link, NUM, border=True)
    for col, q in (("F", 0.25), ("G", 0.5), ("H", 0.75)):
        put(wbm, f"{col}{rr}", f"=PERCENTILE({rng('M', rr)},{q})", f_link, USD2, border=True)
    for col, src in (("I", "F"), ("J", "G"), ("K", "H")):
        put(wbm, f"{col}{rr}", f"={src}{rr}*{A['ratio']}", f_link, USD2, border=True)
B1 = B0 + len(keys) - 1
put(wbm, f"A{B1+2}", "Records sorted by key in Rate_Data, so each key's rates sit in one contiguous block (First row + n). PERCENTILE = Excel PERCENTILE.INC.", f_sub)
wbm.freeze_panes = "A5"
BM = lambda col: f"Rate_Benchmark!${col}${B0}:${col}${B1}"
def bench(col, keycell):
    return f"INDEX({BM(col)},MATCH({keycell},{BM('A')},0))"

# chart: P25/P50/P75 onshore
ch = BarChart(); ch.type = "bar"; ch.style = 10
ch.title = "Onshore hourly rate bands (P25 / P50 / P75)"
ch.y_axis.title = "$ per hour"; ch.x_axis.title = None
data = Reference(wbm, min_col=6, max_col=8, min_row=4, max_row=B1)
cats = Reference(wbm, min_col=1, min_row=B0, max_row=B1)
ch.add_data(data, titles_from_data=True); ch.set_categories(cats)
ch.height = 11; ch.width = 22
ch.roundedCorners = False; ch.legend.overlay = False; ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False
wbm.add_chart(ch, f"A{B1+4}")

# ================= Bids =================
wbd = wb.create_sheet("Bids")
title(wbd, "Vendor bids (ILLUSTRATIVE): 3-year ADM outsourcing deal",
      "Hypothetical vendors and bid values created for this exercise; they are not real companies or real proposals. All blue cells are bid inputs.")
setw(wbd, [36, 18, 16, 16, 16, 4, 14, 14, 14, 14, 14, 14])
header(wbd, 4, 1, ["Commercial terms", "Weight", "Vendor A", "Vendor B", "Vendor C"])
vend = ["Vendor A", "Vendor B", "Vendor C"]
terms = [
    ("name", "Vendor", vend, None),
    ("pos", "Profile (illustrative)", ["Global Tier-1, premium onshore", "Indian Tier-1, balanced", "Mid-tier, aggressive price"], None),
    ("mix", "Offshore mix (% of effort)", [0.60, 0.75, 0.80], PCT),
    ("cola", "Annual rate escalation (COLA)", [0.035, 0.045, 0.050], PCT),
    ("prod", "Annual productivity commitment (FTE reduction, Yr 2-3)", [0.03, 0.05, 0.02], PCT),
    ("fee", "One-time transition fee ($)", [250000, 180000, 120000], USD),
]
BID = {}
r = 5
for k, lab, vals, fmt in terms:
    put(wbd, f"A{r}", lab, border=True)
    for j, v in enumerate(vals):
        col = L(3 + j)
        put(wbd, f"{col}{r}", v, f_in if k != "name" else f_b, fmt, border=True,
            align=Alignment(wrap_text=True) if k == "pos" else None)
    BID[k] = r
    r += 1
wbd.row_dimensions[BID["pos"]].height = 28
r += 1
put(wbd, f"A{r}", "Quality evaluation (score 1-5)", f_b, fill=fill_sec)
for c in "BCDE": wbd[f"{c}{r}"].fill = fill_sec
r += 1
quality = [("Solution & delivery approach", 0.30, [4.5, 4.0, 3.0]),
           ("Relevant experience & references", 0.30, [4.5, 4.0, 3.0]),
           ("Transition plan & risk", 0.20, [4.0, 4.0, 2.5]),
           ("Proposed team quality", 0.20, [4.5, 4.0, 3.5])]
Q0 = r
for lab, w, sc in quality:
    put(wbd, f"A{r}", lab, border=True)
    put(wbd, f"B{r}", w, f_in, PCT, border=True)
    for j, s in enumerate(sc):
        put(wbd, f"{L(3+j)}{r}", s, f_in, "0.0", border=True)
    r += 1
Q1 = r - 1
put(wbd, f"A{r}", "Weighted quality score (out of 5)", f_b, fill=fill_tot, border=True)
put(wbd, f"B{r}", f"=SUM(B{Q0}:B{Q1})", f_b, PCT, fill_tot, border=True)
for j in range(3):
    col = L(3 + j)
    put(wbd, f"{col}{r}", f"=SUMPRODUCT($B${Q0}:$B${Q1},{col}{Q0}:{col}{Q1})", f_b, "0.00", fill_tot, border=True)
BID["q"] = r
r += 2
put(wbd, f"A{r}", "Rate card bid ($ per hour)", f_b, fill=fill_sec)
for c in "BCDEFGHIJKL": wbd[f"{c}{r}"].fill = fill_sec
r += 1
header(wbd, r, 1, ["Role", "Experience band", "Lookup key", "", "", "", "Vendor A onshore", "Vendor A offshore",
                   "Vendor B onshore", "Vendor B offshore", "Vendor C onshore", "Vendor C offshore"])
R0 = r + 1
# illustrative bid rates = multiples of benchmark P50 (written as literal bid inputs)
p50 = df.groupby("key")["current_price"].median()
mult = {"Vendor A": (1.10, 0.36), "Vendor B": (1.00, 0.31), "Vendor C": (0.93, 0.28)}
wiggle = [1.00, 1.04, 0.97, 1.02, 0.95, 1.06]
for i, (role, band, _) in enumerate(team):
    rr = R0 + i
    key = f"{role} | {band}"
    put(wbd, f"A{rr}", f"=Assumptions!A{TEAM0+i}", f_link, border=True)
    put(wbd, f"B{rr}", f"=Assumptions!B{TEAM0+i}", f_link, border=True)
    put(wbd, f"C{rr}", f'=A{rr}&" | "&B{rr}', border=True)
    for j, v in enumerate(vend):
        on_m, off_m = mult[v]
        w = wiggle[(i + j) % len(wiggle)]
        on = round(p50[key] * on_m * w)
        off = round(p50[key] * off_m * (2 - w))
        put(wbd, f"{L(7+2*j)}{rr}", on, f_in, USD, border=True)
        put(wbd, f"{L(8+2*j)}{rr}", off, f_in, USD, border=True)
R1 = R0 + NT - 1
put(wbd, f"A{R1+1}", "Bid rates were set as illustrative multiples of the GSA P50 benchmark to create realistic price dispersion between vendors.", f_sub)
wbd.freeze_panes = "A5"

# ================= TCO_Model =================
wt = wb.create_sheet("TCO_Model")
title(wt, "3-year total cost of ownership (TCO) by vendor vs benchmark",
      "Cost = FTEs x blended rate x billable hours. Blended rate = onshore x (1 - offshore mix) + offshore x offshore mix. Rates escalate by COLA each year; FTEs fall by the productivity commitment.")
setw(wt, [30, 16, 34, 9, 9, 9, 11, 11, 11, 11, 11, 14, 14, 14, 15, 11, 11, 11, 11])
blocks = [("Vendor A", "bid", 0), ("Vendor B", "bid", 1), ("Vendor C", "bid", 2),
          ("Benchmark P50 (fair market)", "G", None), ("Benchmark P25 (aggressive)", "F", None)]
# summary table at top
S0 = 5
header(wt, 4, 1, ["Scenario", "Offshore mix", "COLA", "Productivity", "Transition fee",
                  "Yr1 cost", "Yr2 cost", "Yr3 cost", "3-yr TCO", "Check vs formula",
                  "", "A1 (onshore $)", "A2", "A3", "S1 (on-off spread $)", "S2", "S3", "", ""])
# extra helper header row for capped values beyond col S
for j, t in enumerate(["A'1 (P50-capped)", "A'2", "A'3", "S'1", "S'2", "S'3", "TCO at P50-capped rates"]):
    c = wt.cell(row=4, column=20 + j, value=t); c.font = f_h; c.fill = fill_h; c.border = box
    c.alignment = Alignment(horizontal="center", wrap_text=True)
    wt.column_dimensions[L(20 + j)].width = 14
wt.row_dimensions[4].height = 30
BLK0 = S0 + len(blocks) + 3
SUMROW = {}
hrs = A["hours"]
r = BLK0
for bi, (name, kind, vj) in enumerate(blocks):
    srow = S0 + bi
    SUMROW[name] = srow
    put(wt, f"A{r}", name, f_b, fill=fill_sec)
    for c in range(2, 20): wt.cell(row=r, column=c).fill = fill_sec
    if kind == "bid":
        vc = L(3 + vj)
        mix, cola, prod, fee = (f"Bids!${vc}${BID['mix']}", f"Bids!${vc}${BID['cola']}",
                                f"Bids!${vc}${BID['prod']}", f"Bids!${vc}${BID['fee']}")
    else:
        mix, cola, prod, fee = A["tmix"], A["cola"], A["tprod"], A["bfee"]
    r += 1
    header(wt, r, 1, ["Role", "Band", "Lookup key", "FTE Yr1", "FTE Yr2", "FTE Yr3", "Onshore rate", "Offshore rate",
                      "Blended Yr1", "Blended Yr2", "Blended Yr3", "Cost Yr1 ($)", "Cost Yr2 ($)", "Cost Yr3 ($)",
                      "3-yr cost ($)", "P50 onshore", "P50 offshore", "Capped onshore", "Capped offshore"])
    t0 = r + 1
    for i in range(NT):
        rr = t0 + i
        put(wt, f"A{rr}", f"=Assumptions!A{TEAM0+i}", f_link, border=True)
        put(wt, f"B{rr}", f"=Assumptions!B{TEAM0+i}", f_link, border=True)
        put(wt, f"C{rr}", f'=A{rr}&" | "&B{rr}', border=True)
        put(wt, f"D{rr}", f"=Assumptions!D{TEAM0+i}", f_link, NUM1, border=True)
        put(wt, f"E{rr}", f"=D{rr}*(1-{prod})", fmt=NUM1, border=True)
        put(wt, f"F{rr}", f"=E{rr}*(1-{prod})", fmt=NUM1, border=True)
        if kind == "bid":
            put(wt, f"G{rr}", f"=Bids!{L(7+2*vj)}{R0+i}", f_link, USD2, border=True)
            put(wt, f"H{rr}", f"=Bids!{L(8+2*vj)}{R0+i}", f_link, USD2, border=True)
        else:
            on_col, off_col = kind, {"G": "J", "F": "I"}[kind]
            put(wt, f"G{rr}", "=" + bench(on_col, f"$C{rr}"), f_link, USD2, border=True)
            put(wt, f"H{rr}", "=" + bench(off_col, f"$C{rr}"), f_link, USD2, border=True)
        put(wt, f"I{rr}", f"=G{rr}*(1-{mix})+H{rr}*{mix}", fmt=USD2, border=True)
        put(wt, f"J{rr}", f"=I{rr}*(1+{cola})", fmt=USD2, border=True)
        put(wt, f"K{rr}", f"=J{rr}*(1+{cola})", fmt=USD2, border=True)
        put(wt, f"L{rr}", f"=D{rr}*I{rr}*{hrs}", fmt=USD, border=True)
        put(wt, f"M{rr}", f"=E{rr}*J{rr}*{hrs}", fmt=USD, border=True)
        put(wt, f"N{rr}", f"=F{rr}*K{rr}*{hrs}", fmt=USD, border=True)
        put(wt, f"O{rr}", f"=SUM(L{rr}:N{rr})", fmt=USD, border=True)
        put(wt, f"P{rr}", "=" + bench("G", f"$C{rr}"), f_link, USD2, border=True)
        put(wt, f"Q{rr}", "=" + bench("J", f"$C{rr}"), f_link, USD2, border=True)
        put(wt, f"R{rr}", f"=MIN(G{rr},P{rr})", fmt=USD2, border=True)
        put(wt, f"S{rr}", f"=MIN(H{rr},Q{rr})", fmt=USD2, border=True)
    t1 = t0 + NT - 1
    lab = t1 + 1
    put(wt, f"A{lab}", "Labour cost", f_b, fill=fill_tot, border=True)
    for c in "LMNO":
        put(wt, f"{c}{lab}", f"=SUM({c}{t0}:{c}{t1})", f_b, USD, fill_tot, border=True)
    put(wt, f"A{lab+1}", "One-time transition fee (Yr 1)", border=True)
    put(wt, f"L{lab+1}", f"={fee}", f_link, USD, border=True)
    put(wt, f"O{lab+1}", f"=L{lab+1}", fmt=USD, border=True)
    put(wt, f"A{lab+2}", "Total cost", f_b, fill=fill_tot, border=True)
    for c in "LMNO":
        put(wt, f"{c}{lab+2}", f"=SUM({c}{lab}:{c}{lab+1})", f_b, USD, fill_tot, border=True)
    # summary row
    put(wt, f"A{srow}", name, f_b, border=True)
    put(wt, f"B{srow}", f"={mix}", f_link, PCT, border=True)
    put(wt, f"C{srow}", f"={cola}", f_link, PCT, border=True)
    put(wt, f"D{srow}", f"={prod}", f_link, PCT, border=True)
    put(wt, f"E{srow}", f"={fee}", f_link, USD, border=True)
    put(wt, f"F{srow}", f"=L{lab+2}", fmt=USD, border=True)
    put(wt, f"G{srow}", f"=M{lab+2}", fmt=USD, border=True)
    put(wt, f"H{srow}", f"=N{lab+2}", fmt=USD, border=True)
    put(wt, f"I{srow}", f"=O{lab+2}", f_b, USD, border=True)
    # helpers A_y, S_y (Yr1..3) using FTE cols D,E,F
    for y, fc in enumerate("DEF"):
        put(wt, f"{L(12+y)}{srow}", f"=SUMPRODUCT({fc}{t0}:{fc}{t1},G{t0}:G{t1})*{hrs}", fmt=USD, border=True)
        put(wt, f"{L(15+y)}{srow}", f"=SUMPRODUCT({fc}{t0}:{fc}{t1},G{t0}:G{t1}-H{t0}:H{t1})*{hrs}", fmt=USD, border=True)
        put(wt, f"{L(20+y)}{srow}", f"=SUMPRODUCT({fc}{t0}:{fc}{t1},R{t0}:R{t1})*{hrs}", fmt=USD, border=True)
        put(wt, f"{L(23+y)}{srow}", f"=SUMPRODUCT({fc}{t0}:{fc}{t1},R{t0}:R{t1}-S{t0}:S{t1})*{hrs}", fmt=USD, border=True)
    s = srow
    put(wt, f"Z{s}", f"=E{s}+(T{s}-B{s}*W{s})+(U{s}-B{s}*X{s})*(1+C{s})+(V{s}-B{s}*Y{s})*(1+C{s})^2", fmt=USD, border=True)
    put(wt, f"J{s}", f"=IF(ABS(E{s}+(L{s}-B{s}*O{s})+(M{s}-B{s}*P{s})*(1+C{s})+(N{s}-B{s}*Q{s})*(1+C{s})^2-I{s})<1,\"OK\",\"CHECK\")", border=True)
    r = lab + 4
put(wt, f"A{S0+len(blocks)+1}", "A = onshore-rate labour base, S = onshore-minus-offshore spread base (FTE x rate x hours, Yr-1 prices). TCO = fee + sum over years of (A - mix x S) x (1+COLA)^(yr-1). The Check column re-derives TCO this way.", f_sub)
wt.freeze_panes = "B5"

# ================= Evaluation =================
we = wb.create_sheet("Evaluation")
title(we, "Bid evaluation, recommendation and negotiation levers",
      "Cost score = lowest TCO / vendor TCO x 100. Quality score = weighted score / 5 x 100. Total = cost weight x cost score + quality weight x quality score.")
setw(we, [52, 18, 18, 18, 22, 22])
scen = [b[0] for b in blocks]
header(we, 4, 1, ["Metric"] + scen)
sr = lambda n: SUMROW[n]
def row(r, label, f, fmt, cols=range(5), bold=False):
    put(we, f"A{r}", label, f_b if bold else f_base, border=True)
    for j in cols:
        put(we, f"{L(2+j)}{r}", f(j), f_b if bold else f_base, fmt, border=True)
tsum = lambda j, c: f"TCO_Model!${c}${sr(scen[j])}"
row(5, "3-year TCO ($)", lambda j: "=" + tsum(j, "I"), USD, bold=True)
for j in range(5): we[f"{L(2+j)}5"].font = Font(name=F, size=10, bold=True, color="008000")
row(6, "Gap vs fair market (P50) ($)", lambda j: f"={L(2+j)}5-$E$5", USD)
row(7, "Gap vs fair market (P50) (%)", lambda j: f"=IF($E$5=0,0,{L(2+j)}5/$E$5-1)", PCT)
row(8, "Gap vs aggressive target (P25) (%)", lambda j: f"=IF($F$5=0,0,{L(2+j)}5/$F$5-1)", PCT)
row(9, "Average blended rate, Yr 1 ($/hr)", lambda j: f"=({tsum(j,'F')}-{tsum(j,'E')})/(Assumptions!$D${TEAM1+1}*{hrs})", USD2)
row(10, "Offshore mix", lambda j: "=" + tsum(j, "B"), PCT)
row(11, "Annual COLA", lambda j: "=" + tsum(j, "C"), PCT)
row(12, "Productivity commitment", lambda j: "=" + tsum(j, "D"), PCT)
for rr in range(6, 13):
    for j in range(5):
        if rr in (10, 11, 12): we[f"{L(2+j)}{rr}"].font = f_link
put(we, "A14", "Scoring (vendors only)", f_b, fill=fill_sec)
for c in "BCDEF": we[f"{c}14"].fill = fill_sec
V = range(3)
row(15, "Cost score (0-100)", lambda j: f"=IF({L(2+j)}5=0,0,MIN($B$5:$D$5)/{L(2+j)}5*100)", "0.0", V)
row(16, "Quality score (0-100)", lambda j: f"=Bids!{L(3+j)}{BID['q']}/5*100", "0.0", V)
for j in V: we[f"{L(2+j)}16"].font = f_link
row(17, "Weighted total score", lambda j: f"={A['cw']}*{L(2+j)}15+{A['qw']}*{L(2+j)}16", "0.0", V, bold=True)
row(18, "Rank", lambda j: f"=RANK({L(2+j)}17,$B$17:$D$17)", "0", V)
put(we, "A20", "Recommended vendor (highest weighted score)", f_b, fill=fill_y, border=True)
put(we, "B20", "=INDEX($B$4:$D$4,MATCH(MAX($B$17:$D$17),$B$17:$D$17,0))", f_b, fill=fill_y, border=True)
put(we, "A21", "Lowest-cost vendor", border=True)
put(we, "B21", "=INDEX($B$4:$D$4,MATCH(MIN($B$5:$D$5),$B$5:$D$5,0))", border=True)

put(we, "A23", "Negotiation levers: estimated 3-year savings ($)", f_b, fill=fill_sec)
for c in "BCDEF": we[f"{c}23"].fill = fill_sec
put(we, "A24", "Lever", f_h, fill=fill_h, border=True)
for j in V: put(we, f"{L(2+j)}24", f"={L(2+j)}4", f_h, fill=fill_h, border=True)
def lev1(j):  # rates capped at P50
    return f"={tsum(j,'I')}-{tsum(j,'Z')}"
def term(j, y, c_expr):
    s = sr(scen[j]); m = f"TCO_Model!$B${s}"
    Acol, Scol = "LMN"[y], "OPQ"[y]
    return f"(TCO_Model!${Acol}${s}-{m}*TCO_Model!${Scol}${s})*{c_expr}"
def lev2(j):  # COLA capped
    s = sr(scen[j]); c = f"TCO_Model!$C${s}"; cap = f"MIN({c},{A['cola']})"
    parts = [term(j, y, f"((1+{c})^{y}-(1+{cap})^{y})") for y in (1, 2)]
    return "=" + "+".join(parts)
def lev3(j):  # offshore mix raised to target
    s = sr(scen[j]); m = f"TCO_Model!$B${s}"; c = f"TCO_Model!$C${s}"
    parts = [f"TCO_Model!${'OPQ'[y]}${s}*MAX(0,{A['tmix']}-{m})*(1+{c})^{y}" for y in range(3)]
    return "=" + "+".join(parts)
def lev4(j):  # productivity raised to target (approx on blended labour)
    s = sr(scen[j]); p = f"TCO_Model!$D${s}"
    lab = lambda y: f"(TCO_Model!${'FGH'[y]}${s}-IF({y}=0,TCO_Model!$E${s},0))"
    return (f"=(TCO_Model!$G${s})*(1-(1-MAX({p},{A['tprod']}))/(1-{p}))"
            f"+(TCO_Model!$H${s})*(1-((1-MAX({p},{A['tprod']}))/(1-{p}))^2)")
levers = [("1. Align rates to fair market (cap each role at P50)", lev1),
          ("2. Cap annual COLA at the target ceiling", lev2),
          ("3. Raise offshore mix to the target level", lev3),
          ("4. Raise productivity commitment to the target", lev4)]
for i, (lab, fn) in enumerate(levers):
    rr = 25 + i
    put(we, f"A{rr}", lab, border=True)
    for j in V:
        put(we, f"{L(2+j)}{rr}", fn(j), fmt=USD, border=True)
put(we, "A29", "Total estimated savings (levers added; overlap ignored)", f_b, fill=fill_tot, border=True)
put(we, "A30", "Savings as % of bid TCO", border=True)
put(we, "A31", "Negotiated TCO estimate ($)", f_b, border=True)
put(we, "A32", "Negotiated TCO vs fair market (P50) (%)", border=True)
for j in V:
    c = L(2 + j)
    put(we, f"{c}29", f"=SUM({c}25:{c}28)", f_b, USD, fill_tot, border=True)
    put(we, f"{c}30", f"=IF({c}5=0,0,{c}29/{c}5)", fmt=PCT, border=True)
    put(we, f"{c}31", f"={c}5-{c}29", f_b, USD, border=True)
    put(we, f"{c}32", f"=IF($E$5=0,0,{c}31/$E$5-1)", fmt=PCT, border=True)
put(we, "A34", "Headline for recommended vendor", f_b, fill=fill_y, border=True)
hl = [("Bid TCO ($)", 5, USD), ("Estimated savings from levers ($)", 29, USD), ("Savings (%)", 30, PCT),
      ("Negotiated TCO ($)", 31, USD), ("Negotiated TCO vs P50 (%)", 32, PCT)]
for i, (lab, rr, fmt) in enumerate(hl):
    put(we, f"A{35+i}", lab, border=True)
    put(we, f"B{35+i}", f"=INDEX($B${rr}:$D${rr},MATCH($B$20,$B$4:$D$4,0))", f_b, fmt, border=True)
put(we, "A41", "Levers are estimated one at a time against the bid and then added, so overlaps between them are ignored. Treat the total as an indicative negotiation target.", f_sub)
put(we, "A42", "Lever 4 applies the productivity uplift to Yr-2/Yr-3 cost (labour only; the transition fee sits in Yr 1).", f_sub)

ch2 = BarChart(); ch2.type = "col"; ch2.style = 10
ch2.title = "3-year TCO: bids vs benchmark ($)"
ch2.add_data(Reference(we, min_col=2, max_col=6, min_row=5, max_row=5), from_rows=True, titles_from_data=False)
ch2.set_categories(Reference(we, min_col=2, max_col=6, min_row=4, max_row=4))
ch2.legend = None; ch2.height = 8; ch2.width = 18
ch2.roundedCorners = False; ch2.title.overlay = False
ch2.x_axis.delete = False; ch2.y_axis.delete = False
ch2.y_axis.numFmt = '$#,##0'
we.add_chart(ch2, "H4")

# ================= Sensitivity =================
ws = wb.create_sheet("Sensitivity")
title(ws, "Sensitivity: 3-year TCO by offshore mix and annual COLA",
      "Pick a vendor in B4. Each cell recomputes TCO = fee + sum of (A - mix x S) x (1 + COLA)^(yr-1), holding that vendor's rates and FTE path fixed.")
setw(ws, [30, 14, 14, 14, 14, 14, 14, 14, 14])
put(ws, "A4", "Vendor to test", f_b, border=True)
put(ws, "B4", "Vendor B", f_in, fill=fill_y, border=True)
dv = DataValidation(type="list", formula1='"Vendor A,Vendor B,Vendor C"', allow_blank=False)
ws.add_data_validation(dv); dv.add("B4")
put(ws, "A5", "Current bid TCO ($)", border=True)
names = f"TCO_Model!$A${S0}:$A${S0+2}"
pick = lambda col: f"INDEX(TCO_Model!${col}${S0}:${col}${S0+2},MATCH($B$4,{names},0))"
put(ws, "B5", "=" + pick("I"), f_link, USD, border=True)
put(ws, "A6", "Current offshore mix / COLA", border=True)
put(ws, "B6", "=" + pick("B"), f_link, PCT, border=True)
put(ws, "C6", "=" + pick("C"), f_link, PCT, border=True)
put(ws, "A8", "Offshore mix (rows) x COLA (columns)", f_b)
mixes = [0.50, 0.55, 0.60, 0.65, 0.70, 0.75, 0.80, 0.85]
colas = [0.02, 0.03, 0.04, 0.05, 0.06]
put(ws, "A9", "Offshore mix \\ COLA", f_h, fill=fill_h, border=True)
for j, c in enumerate(colas):
    put(ws, f"{L(2+j)}9", c, Font(name=F, size=10, bold=True, color="0000FF"), PCT, fill_sec, border=True)
for i, m in enumerate(mixes):
    rr = 10 + i
    put(ws, f"A{rr}", m, Font(name=F, size=10, bold=True, color="0000FF"), PCT, fill_sec, border=True)
    for j in range(len(colas)):
        cc = L(2 + j)
        f = (f"={pick('E')}+({pick('L')}-$A{rr}*{pick('O')})+({pick('M')}-$A{rr}*{pick('P')})*(1+{cc}$9)"
             f"+({pick('N')}-$A{rr}*{pick('Q')})*(1+{cc}$9)^2")
        put(ws, f"{cc}{rr}", f, fmt=USD, border=True)
put(ws, f"A{10+len(mixes)+1}", "Read across a row to see the cost of rate escalation; read down a column to see the value of more offshore delivery.", f_sub)

# ================= Cover =================
wc = wb.create_sheet("Cover", 0)
setw(wc, [3, 30, 95])
put(wc, "B2", "IT Services Rate-Card Benchmark & Bid Evaluation Model", Font(name=F, size=16, bold=True, color="1F3A5A"))
put(wc, "B3", "3-year Application Development & Maintenance (ADM) outsourcing deal  |  Yash Satsangi  |  December 2026", f_sub)
lines = [
    ("Purpose", "Benchmark IT labour rates from public data, then evaluate three vendor bids on 3-year TCO and quality, recommend a vendor and size the negotiation levers."),
    ("How to use", "Change blue cells on Assumptions (scope, hours, offshore ratio, targets, weights) and Bids (vendor terms, rates, quality scores). Everything else recalculates."),
    ("Colour code", "Blue text = input  |  Black = formula  |  Green = link to another sheet  |  Yellow fill = key assumption / headline result"),
    ("Sheets", "Assumptions > Rate_Data (24.6k GSA records) > Rate_Benchmark (P25/P50/P75 by role & band) > Bids > TCO_Model > Evaluation > Sensitivity"),
    ("Rate source", "U.S. General Services Administration CALC+ ceiling rates (api.gsa.gov/acquisition/calc/v3), pulled 13 Dec 2026; filtered to 5 IT roles, no clearance, $20-$350/hr, de-duplicated."),
    ("Key caveats", "GSA rates are US federal ceiling (maximum) prices, so they sit above typical commercial rates. Offshore rates use an assumed ratio, not observed data. Vendors and bids are hypothetical and illustrative. Levers are additive estimates that ignore overlap."),
]
for i, (k, v) in enumerate(lines):
    rr = 5 + i * 2
    put(wc, f"B{rr}", k, f_b)
    put(wc, f"C{rr}", v, align=Alignment(wrap_text=True, vertical="top"))
    wc.row_dimensions[rr].height = 30
put(wc, "B18", "Headline results", f_b, fill=fill_y)
res = [("Recommended vendor", "=Evaluation!B20", None),
       ("Recommended vendor bid TCO ($)", "=Evaluation!B35", USD),
       ("Fair-market TCO, P50 benchmark ($)", "=Evaluation!E5", USD),
       ("Estimated savings from 4 levers ($)", "=Evaluation!B36", USD),
       ("Negotiated TCO vs fair market (%)", "=Evaluation!B39", PCT)]
for i, (k, f, fmt) in enumerate(res):
    put(wc, f"B{19+i}", k, border=True)
    put(wc, f"C{19+i}", f, f_link, fmt, border=True, align=Alignment(horizontal="left"))

for sh in wb.worksheets:
    sh.sheet_view.showGridLines = False
from openpyxl.workbook.properties import CalcProperties
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb.save(OUT)
print("saved", OUT, "rows", len(df))
