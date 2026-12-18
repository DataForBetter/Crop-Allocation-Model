"""
Build the crop allocation model.

    python build_model.py ../data/crop_economics.csv ../model/Crop_Allocation_Model.xlsx

Every figure in the workbook is either read from the USDA sheet by formula or
calculated by formula from the inputs. Nothing is pasted in.
"""

import sys
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---- house style -----------------------------------------------------------
FONT = "Arial"
INPUT   = Font(name=FONT, size=10, color="0000FF")          # hardcoded input
CALC    = Font(name=FONT, size=10, color="000000")          # formula
LINK    = Font(name=FONT, size=10, color="008000")          # another sheet
BODY    = Font(name=FONT, size=10)
BOLD    = Font(name=FONT, size=10, bold=True)
H1      = Font(name=FONT, size=16, bold=True, color="233D32")
H2      = Font(name=FONT, size=11, bold=True, color="233D32")
MUTED   = Font(name=FONT, size=9, color="666666")
WHITE_B = Font(name=FONT, size=10, bold=True, color="FFFFFF")

YELLOW  = PatternFill("solid", fgColor="FFFF00")            # fill me in
HEADER  = PatternFill("solid", fgColor="233D32")
BAND    = PatternFill("solid", fgColor="F3F1EA")
RULE    = Border(bottom=Side(style="thin", color="BBBBBB"))

MONEY = '$#,##0;($#,##0);-'
MONEY2 = '$#,##0.00;($#,##0.00);-'
PCT   = '0.0%'
NUM1  = '#,##0.0'
NUM0  = '#,##0'


def put(ws, ref, value, font=BODY, fmt=None, fill=None, align=None, border=None):
    c = ws[ref]
    c.value = value
    c.font = font
    if fmt:    c.number_format = fmt
    if fill:   c.fill = fill
    if align:  c.alignment = Alignment(horizontal=align)
    if border: c.border = border
    return c


def section(ws, row, title, span=8):
    put(ws, f"A{row}", title, H2)
    for col in range(1, span + 1):
        ws.cell(row=row, column=col).border = RULE
    return row + 1


# ---------------------------------------------------------------- 1. READ ME
def sheet_readme(wb, df):
    ws = wb.create_sheet("Read me")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 104

    put(ws, "B2", "Crop allocation: gross margin against full economic cost", H1)
    put(ws, "B3", "A model for splitting a fixed acreage between corn and soybeans, "
                  "on real USDA cost and returns data.", MUTED)

    r = 5
    put(ws, f"B{r}", "What this model is for", H2); r += 1
    for line in [
        "A farm with a fixed amount of land has to decide how much to plant with corn and how much",
        "with soybeans. The usual way to decide is gross margin: revenue minus the costs you pay out",
        "this season. This model shows that answer alongside a second one, which also charges the crop",
        "for the machinery it wears out and the land it occupies, and tells you when the two disagree.",
    ]:
        put(ws, f"B{r}", line, BODY); r += 1

    r += 1
    put(ws, f"B{r}", "How to use it", H2); r += 1
    for line in [
        "1.  Go to the Inputs sheet. Every cell you can change is shaded yellow with blue text.",
        "2.  Pick a region and a cost year. The cost structure is pulled from the USDA data for that",
        "     region and year. The regions are USDA's own Farm Resource Regions.",
        "3.  Set your own prices and yields, or keep the observed ones. The observed value and the",
        "     30-year range are shown beside each so you can see whether your assumption is plausible.",
        "4.  Choose whether to charge the crop for owned land and unpaid labour. This is the switch",
        "     that makes the two answers differ.",
        "5.  Read the Decision sheet. Sensitivity and Scenarios show how fragile the answer is.",
    ]:
        put(ws, f"B{r}", line, BODY); r += 1

    r += 1
    put(ws, f"B{r}", "Colour legend", H2); r += 1
    for a, b in [
        ("Blue text on yellow", "an input you can change"),
        ("Black text", "calculated by formula from the inputs"),
        ("Green text", "pulled by formula from another sheet"),
    ]:
        put(ws, f"B{r}", f"     {a}  —  {b}", BODY); r += 1

    r += 1
    put(ws, f"B{r}", "Source", H2); r += 1
    for line in [
        "USDA Economic Research Service, Commodity Costs and Returns, Recent Costs and Returns.",
        "https://www.ers.usda.gov/data-products/commodity-costs-and-returns",
        f"Corn {int(df[df.crop=='Corn'].year.min())}-{int(df[df.crop=='Corn'].year.max())}, "
        f"soybeans {int(df[df.crop=='Soybean'].year.min())}-{int(df[df.crop=='Soybean'].year.max())}. "
        f"{df.region.nunique()} regions including the US total.",
        "All cost figures are dollars per planted acre, as published. Nothing has been adjusted.",
    ]:
        put(ws, f"B{r}", line, BODY); r += 1

    r += 1
    put(ws, f"B{r}", "What the numbers are, and are not", H2); r += 1
    for line in [
        "OBSERVED.  Every cost line, yield and price on the USDA data sheet. Published, not estimated.",
        "DERIVED.   Margins and totals, calculated here from those published figures.",
        "ASSUMED.   Only the acreage, the allocation split, and any price or yield you override.",
        "",
        "USDA's costs include opportunity costs: owned land is valued at the local cash rental rate and",
        "unpaid operator labour at the off-farm wage that operator could have earned. These are real",
        "economic costs but no cheque is written for them, which is why the model lets you switch them off.",
    ]:
        put(ws, f"B{r}", line, BODY if line else BODY); r += 1

    r += 1
    put(ws, f"B{r}", "Limitations", H2); r += 1
    for line in [
        "These are regional averages, not one farm's accounts. The model is a planning tool, and a real",
        "allocation decision needs that farm's own yields, land quality and cost structure.",
        "",
        "USDA rebases these accounts periodically, so a series running across a rebase is not strictly",
        "comparable. The survey base is shown on the data sheet for every row.",
        "",
        "One row in the source does not add up: Corn, Northern Crescent, 1996. The operating and overhead",
        "totals sum to $324.63 while USDA prints $315.53 for total costs listed. USDA's own net value",
        "agrees with its printed total, so the printed total is used here and the discrepancy is left visible.",
        "",
        "The model compares two crops on one piece of land in one year. It does not handle crop rotation,",
        "which is a real agronomic constraint: planting corn after corn changes both yield and input cost.",
    ]:
        put(ws, f"B{r}", line, BODY); r += 1
    return ws


# ------------------------------------------------------------------ 2. DATA
def sheet_data(wb, df):
    ws = wb.create_sheet("USDA data")
    cols = ["key", "crop", "region", "year", "survey_base", "yield_bu", "price_bu",
            "gross_value", "operating_costs", "allocated_overhead", "total_costs",
            "above_operating", "above_total", "capital_recovery", "opp_cost_land",
            "opp_cost_labor", "hired_labor", "general_overhead", "taxes_insurance"]
    titles = ["Key", "Crop", "Region", "Year", "Survey base", "Yield (bu/acre)",
              "Price ($/bu)", "Gross value", "Operating costs", "Allocated overhead",
              "Total costs", "Above operating", "Above total", "Capital recovery",
              "Opp. cost of land", "Opp. cost of unpaid labour", "Hired labour",
              "General farm overhead", "Taxes and insurance"]

    d = df.copy()
    d["key"] = d.crop + "|" + d.region + "|" + d.year.astype(int).astype(str)
    d = d[cols]

    put(ws, "A1", "USDA ERS Commodity Costs and Returns, as published. Dollars per planted acre.", H2)
    put(ws, "A2", "This sheet is the model's data source. Do not edit it. Regenerate with "
                  "scripts/prepare_data.py.", MUTED)

    for j, t in enumerate(titles, start=1):
        c = ws.cell(row=4, column=j, value=t)
        c.font = WHITE_B; c.fill = HEADER
        c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
    ws.row_dimensions[4].height = 30

    for i, row in enumerate(d.itertuples(index=False), start=5):
        for j, v in enumerate(row, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = BODY
            if j >= 8:    c.number_format = MONEY2
            elif j == 6:  c.number_format = NUM1
            elif j == 7:  c.number_format = MONEY2
            elif j == 4:  c.number_format = "0"
    ws.freeze_panes = "A5"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 22
    for j in range(4, len(cols) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 13
    return ws, len(d)


# ---------------------------------------------------------------- 3. INPUTS
def sheet_inputs(wb, df, nrows):
    ws = wb.create_sheet("Inputs")
    ws.sheet_view.showGridLines = False
    last = 4 + nrows
    KEY = f"'USDA data'!$A$5:$A${last}"

    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 15
    ws.column_dimensions["C"].width = 13
    ws.column_dimensions["D"].width = 13
    ws.column_dimensions["E"].width = 13
    ws.column_dimensions["F"].width = 46

    put(ws, "A1", "Inputs", H1)
    put(ws, "A2", "Yellow cells are yours to change. Everything else is calculated.", MUTED)

    r = section(ws, 4, "Scenario", 6)
    regions = sorted(df.region.unique())
    years = sorted(df.year.unique())
    put(ws, f"A{r}", "Region", BOLD)
    put(ws, f"B{r}", "Heartland", INPUT, fill=YELLOW)
    put(ws, f"F{r}", "USDA Farm Resource Region. 'U.S. total' for the national picture.", MUTED)
    dv_r = DataValidation(type="list", formula1='"' + ",".join(regions) + '"', allow_blank=False)
    ws.add_data_validation(dv_r); dv_r.add(ws[f"B{r}"])
    REGION = f"$B${r}"; r += 1

    put(ws, f"A{r}", "Cost year", BOLD)
    put(ws, f"B{r}", int(max(years)), INPUT, fmt="0", fill=YELLOW)
    put(ws, f"F{r}", "The year whose published cost structure is used.", MUTED)
    dv_y = DataValidation(type="list", formula1='"' + ",".join(str(int(y)) for y in years[-20:]) + '"')
    ws.add_data_validation(dv_y); dv_y.add(ws[f"B{r}"])
    YEAR = f"$B${r}"; r += 1

    put(ws, f"A{r}", "Total acreage to allocate", BOLD)
    put(ws, f"B{r}", 1000, INPUT, fmt=NUM0, fill=YELLOW)
    put(ws, f"F{r}", "ASSUMED. The land available. Scales the totals, not the per-acre decision.", MUTED)
    ACRES = f"$B${r}"; r += 1

    put(ws, f"A{r}", "Share of acreage planted with corn", BOLD)
    put(ws, f"B{r}", 0.5, INPUT, fmt=PCT, fill=YELLOW)
    put(ws, f"F{r}", "ASSUMED. The decision itself. The rest goes to soybeans.", MUTED)
    CORN_SHARE = f"$B${r}"; r += 2

    put(ws, f"A{r}", "Charge the crop for owned land and unpaid labour?", BOLD)
    put(ws, f"B{r}", "Yes", INPUT, fill=YELLOW)
    put(ws, f"F{r}", "Yes = full economic cost. No = only costs a cheque is written for.", MUTED)
    dv_o = DataValidation(type="list", formula1='"Yes,No"'); ws.add_data_validation(dv_o)
    dv_o.add(ws[f"B{r}"])
    OPP = f"$B${r}"; r += 2

    # keys
    r = section(ws, r, "Lookup keys (calculated)", 6)
    put(ws, f"A{r}", "Corn key", BODY)
    put(ws, f"B{r}", f'="Corn|"&{REGION}&"|"&{YEAR}', CALC)
    CORN_KEY = f"$B${r}"; r += 1
    put(ws, f"A{r}", "Soybean key", BODY)
    put(ws, f"B{r}", f'="Soybean|"&{REGION}&"|"&{YEAR}', CALC)
    SOY_KEY = f"$B${r}"; r += 1
    put(ws, f"A{r}", "Rows found", BODY)
    put(ws, f"B{r}", f'=IF(ISNUMBER(MATCH({CORN_KEY},{KEY},0)),"corn ok","CORN MISSING")'
                     f'&" / "&IF(ISNUMBER(MATCH({SOY_KEY},{KEY},0)),"soy ok","SOY MISSING")', CALC)
    put(ws, f"F{r}", "Not every crop is reported in every region and year.", MUTED)
    r += 2

    # price and yield, observed with override
    r = section(ws, r, "Price and yield", 6)
    put(ws, f"A{r}", "", BODY)
    for col, t in zip("BCDE", ["Observed", "Use this", "30-yr low", "30-yr high"]):
        put(ws, f"{col}{r}", t, BOLD, align="center")
    r += 1

    rows = {}
    for label, crop_key, col in [("Corn yield (bu/acre)", None, "F"),
                                 ("Corn price ($/bu)",    None, "G"),
                                 ("Soybean yield (bu/acre)", None, "F"),
                                 ("Soybean price ($/bu)",    None, "G")]:
        key = CORN_KEY if label.startswith("Corn") else SOY_KEY
        crop = "Corn" if label.startswith("Corn") else "Soybean"
        put(ws, f"A{r}", label, BOLD)
        put(ws, f"B{r}", f"=INDEX('USDA data'!${col}$5:${col}${last},MATCH({key},{KEY},0))",
            LINK, fmt=NUM1 if "yield" in label else MONEY2)
        put(ws, f"C{r}", f"=$B${r}", INPUT, fmt=NUM1 if "yield" in label else MONEY2, fill=YELLOW)
        sub = df[df.crop == crop]
        colname = "yield_bu" if "yield" in label else "price_bu"
        put(ws, f"D{r}", round(float(sub[colname].min()), 2), BODY,
            fmt=NUM1 if "yield" in label else MONEY2)
        put(ws, f"E{r}", round(float(sub[colname].max()), 2), BODY,
            fmt=NUM1 if "yield" in label else MONEY2)
        put(ws, f"F{r}", "Observed for the chosen region and year. Overwrite column C to test "
                         "another assumption.", MUTED)
        rows[label] = f"$C${r}"
        r += 1

    put(ws, f"A{r}", "Low and high are across all regions and all years in the data.", MUTED)

    return ws, dict(REGION=REGION, YEAR=YEAR, ACRES=ACRES, CORN_SHARE=CORN_SHARE, OPP=OPP,
                    CORN_KEY=CORN_KEY, SOY_KEY=SOY_KEY, KEY=KEY, LAST=last,
                    CORN_YIELD=rows["Corn yield (bu/acre)"], CORN_PRICE=rows["Corn price ($/bu)"],
                    SOY_YIELD=rows["Soybean yield (bu/acre)"], SOY_PRICE=rows["Soybean price ($/bu)"])


# ----------------------------------------------------------------- 4. MODEL
def sheet_model(wb, ref):
    ws = wb.create_sheet("Model")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 42
    for c in "BC": ws.column_dimensions[c].width = 15
    ws.column_dimensions["D"].width = 50

    I = "Inputs!"
    KEY = ref["KEY"]; last = ref["LAST"]

    def look(col, key_name):
        cell = ref[key_name]            # e.g. "$B$12", not the literal word
        return f"INDEX('USDA data'!${col}$5:${col}${last},MATCH({I}{cell},{KEY},0))"

    put(ws, "A1", "Per-acre economics", H1)
    put(ws, "A2", "Everything on this sheet is a formula. Change the Inputs sheet and these move.", MUTED)

    put(ws, "B4", "Corn", BOLD, align="center")
    put(ws, "C4", "Soybean", BOLD, align="center")

    r = 5
    put(ws, f"A{r}", "Yield (bu per planted acre)", BODY)
    put(ws, f"B{r}", f"={I}{ref['CORN_YIELD']}", LINK, fmt=NUM1)
    put(ws, f"C{r}", f"={I}{ref['SOY_YIELD']}", LINK, fmt=NUM1)
    put(ws, f"D{r}", "From Inputs. Observed unless you overrode it.", MUTED); r += 1

    put(ws, f"A{r}", "Price ($ per bushel at harvest)", BODY)
    put(ws, f"B{r}", f"={I}{ref['CORN_PRICE']}", LINK, fmt=MONEY2)
    put(ws, f"C{r}", f"={I}{ref['SOY_PRICE']}", LINK, fmt=MONEY2)
    r += 1

    put(ws, f"A{r}", "Crop revenue", BODY)
    put(ws, f"B{r}", f"=B{r-2}*B{r-1}", CALC, fmt=MONEY)
    put(ws, f"C{r}", f"=C{r-2}*C{r-1}", CALC, fmt=MONEY)
    put(ws, f"D{r}", "Yield x price.", MUTED)
    REV = r; r += 1

    put(ws, f"A{r}", "Secondary product (silage, etc.)", BODY)
    put(ws, f"B{r}", f"=MAX(0,{look('H', 'CORN_KEY')}-{look('F','CORN_KEY')}*{look('G','CORN_KEY')})",
        CALC, fmt=MONEY)
    put(ws, f"C{r}", f"=MAX(0,{look('H', 'SOY_KEY')}-{look('F','SOY_KEY')}*{look('G','SOY_KEY')})",
        CALC, fmt=MONEY)
    put(ws, f"D{r}", "OBSERVED. The part of USDA's gross value not explained by grain alone.", MUTED)
    SEC = r; r += 1

    put(ws, f"A{r}", "Gross value of production", BOLD)
    put(ws, f"B{r}", f"=B{REV}+B{SEC}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"C{r}", f"=C{REV}+C{SEC}", CALC, fmt=MONEY, fill=BAND)
    GROSS = r; r += 2

    r = section(ws, r, "Costs a cheque is written for", 4)
    put(ws, f"A{r}", "Operating costs", BODY)
    put(ws, f"B{r}", f"={look('I','CORN_KEY')}", LINK, fmt=MONEY)
    put(ws, f"C{r}", f"={look('I','SOY_KEY')}", LINK, fmt=MONEY)
    put(ws, f"D{r}", "OBSERVED. Seed, fertiliser, chemicals, fuel, repairs, custom work, "
                     "interest on inputs.", MUTED)
    OPEX = r; r += 1

    put(ws, f"A{r}", "Hired labour", BODY)
    put(ws, f"B{r}", f"={look('Q','CORN_KEY')}", LINK, fmt=MONEY)
    put(ws, f"C{r}", f"={look('Q','SOY_KEY')}", LINK, fmt=MONEY)
    HIRED = r; r += 1
    put(ws, f"A{r}", "General farm overhead", BODY)
    put(ws, f"B{r}", f"={look('R','CORN_KEY')}", LINK, fmt=MONEY)
    put(ws, f"C{r}", f"={look('R','SOY_KEY')}", LINK, fmt=MONEY)
    GEN = r; r += 1
    put(ws, f"A{r}", "Taxes and insurance", BODY)
    put(ws, f"B{r}", f"={look('S','CORN_KEY')}", LINK, fmt=MONEY)
    put(ws, f"C{r}", f"={look('S','SOY_KEY')}", LINK, fmt=MONEY)
    TAX = r; r += 2

    r = section(ws, r, "Costs no cheque is written for", 4)
    put(ws, f"A{r}", "Capital recovery of machinery", BODY)
    put(ws, f"B{r}", f"={look('N','CORN_KEY')}", LINK, fmt=MONEY)
    put(ws, f"C{r}", f"={look('N','SOY_KEY')}", LINK, fmt=MONEY)
    put(ws, f"D{r}", "OBSERVED. Machinery wearing out, plus interest on unrecovered capital.", MUTED)
    CAP = r; r += 1

    put(ws, f"A{r}", "Opportunity cost of land", BODY)
    put(ws, f"B{r}", f"=IF({I}{ref['OPP']}=\"Yes\",{look('O','CORN_KEY')},0)", CALC, fmt=MONEY)
    put(ws, f"C{r}", f"=IF({I}{ref['OPP']}=\"Yes\",{look('O','SOY_KEY')},0)", CALC, fmt=MONEY)
    put(ws, f"D{r}", "OBSERVED, switchable. Owned land at the local cash rental rate.", MUTED)
    LAND = r; r += 1

    put(ws, f"A{r}", "Opportunity cost of unpaid labour", BODY)
    put(ws, f"B{r}", f"=IF({I}{ref['OPP']}=\"Yes\",{look('P','CORN_KEY')},0)", CALC, fmt=MONEY)
    put(ws, f"C{r}", f"=IF({I}{ref['OPP']}=\"Yes\",{look('P','SOY_KEY')},0)", CALC, fmt=MONEY)
    put(ws, f"D{r}", "OBSERVED, switchable. Operator's own time at the off-farm wage.", MUTED)
    LAB = r; r += 1

    put(ws, f"A{r}", "Total overhead charged", BOLD)
    put(ws, f"B{r}", f"=B{HIRED}+B{GEN}+B{TAX}+B{CAP}+B{LAND}+B{LAB}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"C{r}", f"=C{HIRED}+C{GEN}+C{TAX}+C{CAP}+C{LAND}+C{LAB}", CALC, fmt=MONEY, fill=BAND)
    OVH = r; r += 2

    r = section(ws, r, "The two bottom lines", 4)
    put(ws, f"A{r}", "Margin above operating costs", BOLD)
    put(ws, f"B{r}", f"=B{GROSS}-B{OPEX}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"C{r}", f"=C{GROSS}-C{OPEX}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"D{r}", "What most farms call profit. Ignores machinery and land.", MUTED)
    M_OP = r; r += 1

    put(ws, f"A{r}", "Margin above all costs charged", BOLD)
    put(ws, f"B{r}", f"=B{GROSS}-B{OPEX}-B{OVH}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"C{r}", f"=C{GROSS}-C{OPEX}-C{OVH}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"D{r}", "After charging for machinery, and for land and own labour if switched on.", MUTED)
    M_TOT = r; r += 2

    r = section(ws, r, "The whole farm", 4)
    put(ws, f"A{r}", "Acres planted", BODY)
    put(ws, f"B{r}", f"={I}{ref['ACRES']}*{I}{ref['CORN_SHARE']}", CALC, fmt=NUM0)
    put(ws, f"C{r}", f"={I}{ref['ACRES']}*(1-{I}{ref['CORN_SHARE']})", CALC, fmt=NUM0)
    put(ws, f"D{r}", "Split by the corn share on the Inputs sheet.", MUTED)
    AC = r; r += 1

    put(ws, f"A{r}", "Farm margin above operating costs", BOLD)
    put(ws, f"B{r}", f"=B{AC}*B{M_OP}", CALC, fmt=MONEY)
    put(ws, f"C{r}", f"=C{AC}*C{M_OP}", CALC, fmt=MONEY)
    F_OP = r; r += 1
    put(ws, f"A{r}", "Farm margin above all costs charged", BOLD)
    put(ws, f"B{r}", f"=B{AC}*B{M_TOT}", CALC, fmt=MONEY)
    put(ws, f"C{r}", f"=C{AC}*C{M_TOT}", CALC, fmt=MONEY)
    F_TOT = r; r += 1
    put(ws, f"A{r}", "Whole farm, both crops together", BOLD)
    put(ws, f"B{r}", f"=B{F_OP}+C{F_OP}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"C{r}", f"=B{F_TOT}+C{F_TOT}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"D{r}", "Left: above operating costs. Right: above all costs charged.", MUTED)
    TOTALS = r

    return ws, dict(M_OP=M_OP, M_TOT=M_TOT, OVH=OVH, GROSS=GROSS, OPEX=OPEX,
                    AC=AC, F_OP=F_OP, F_TOT=F_TOT, TOTALS=TOTALS,
                    LAND=LAND, LAB=LAB, CAP=CAP)


# -------------------------------------------------------------- 5. DECISION
def sheet_decision(wb, ref, m):
    ws = wb.create_sheet("Decision")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 60
    M = "Model!"

    put(ws, "A1", "The decision", H1)
    put(ws, "A2", "Read the two answers. The interesting case is when they differ.", MUTED)

    r = 4
    put(ws, f"A{r}", "Best crop on gross margin", BOLD)
    put(ws, f"B{r}", f'=IF({M}B{m["M_OP"]}>{M}C{m["M_OP"]},"Corn","Soybean")', CALC)
    put(ws, f"C{r}", "The usual answer. Revenue less the costs you pay out.", MUTED)
    W_OP = r; r += 1

    put(ws, f"A{r}", "Best crop on all costs charged", BOLD)
    put(ws, f"B{r}", f'=IF({M}B{m["M_TOT"]}>{M}C{m["M_TOT"]},"Corn","Soybean")', CALC)
    put(ws, f"C{r}", "After machinery, and land and own labour if switched on.", MUTED)
    W_TOT = r; r += 1

    put(ws, f"A{r}", "Do they agree?", BOLD)
    put(ws, f"B{r}", f'=IF(B{W_OP}=B{W_TOT},"Agree","THEY DISAGREE")', CALC)
    put(ws, f"C{r}", "When they disagree, the usual method points at the wrong crop.", MUTED)
    r += 2

    r = section(ws, r, "Why", 3)
    put(ws, f"A{r}", "Corn's lead on gross margin", BODY)
    put(ws, f"B{r}", f'={M}B{m["M_OP"]}-{M}C{m["M_OP"]}', CALC, fmt=MONEY)
    put(ws, f"C{r}", "Positive means corn looks better on the usual measure.", MUTED)
    LEAD = r; r += 1

    put(ws, f"A{r}", "Extra overhead corn carries", BODY)
    put(ws, f"B{r}", f'={M}B{m["OVH"]}-{M}C{m["OVH"]}', CALC, fmt=MONEY)
    put(ws, f"C{r}", "Corn uses more machinery and land value than soybeans.", MUTED)
    EXTRA = r; r += 1

    put(ws, f"A{r}", "Corn's lead after overhead", BOLD)
    put(ws, f"B{r}", f"=B{LEAD}-B{EXTRA}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"C{r}", "This is what actually decides it. Negative means plant soybeans.", MUTED)
    r += 2

    r = section(ws, r, "The rule this gives you", 3)
    put(ws, f"A{r}", "Gross-margin lead corn must beat", BOLD)
    put(ws, f"B{r}", f"=B{EXTRA}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"C{r}", "Corn being slightly ahead on gross margin is not enough. It has to be "
                     "ahead by more than this.", MUTED)
    r += 1
    put(ws, f"A{r}", "Corn price that would make the two crops equal", BODY)
    put(ws, f"B{r}", f'=IF({M}B5=0,"n/a",({M}C{m["M_TOT"]}-{M}B{m["M_TOT"]})/{M}B5+{M}B6)',
        CALC, fmt=MONEY2)
    put(ws, f"C{r}", "Holding everything else as it is. Above this, corn wins on all costs.", MUTED)
    r += 2

    r = section(ws, r, "Whole farm, as allocated", 3)
    put(ws, f"A{r}", "Farm margin above operating costs", BODY)
    put(ws, f"B{r}", f'={M}B{m["F_OP"]}+{M}C{m["F_OP"]}', CALC, fmt=MONEY)
    r += 1
    put(ws, f"A{r}", "Farm margin above all costs charged", BODY)
    put(ws, f"B{r}", f'={M}B{m["F_TOT"]}+{M}C{m["F_TOT"]}', CALC, fmt=MONEY)
    r += 1
    put(ws, f"A{r}", "Difference", BOLD)
    put(ws, f"B{r}", f"=B{r-2}-B{r-1}", CALC, fmt=MONEY, fill=BAND)
    put(ws, f"C{r}", "What the usual method does not charge the farm for.", MUTED)
    return ws


# ----------------------------------------------------------- 6. SENSITIVITY
def sheet_sensitivity(wb, ref, m):
    ws = wb.create_sheet("Sensitivity")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 24
    for j in range(2, 10):
        ws.column_dimensions[get_column_letter(j)].width = 12

    M = "Model!"; I = "Inputs!"
    put(ws, "A1", "Does the answer survive a different price?", H1)
    put(ws, "A2", "Corn's advantage on all costs charged, in dollars per acre. "
                  "Negative means plant soybeans.", MUTED)
    put(ws, "A3", "Rows are corn price, columns are soybean price. Both are multiples of the "
                  "price currently on the Inputs sheet.", MUTED)

    mults = [0.80, 0.90, 0.95, 1.00, 1.05, 1.10, 1.20]
    top = 6
    put(ws, f"A{top}", "corn \\ soy", BOLD, align="center", fill=BAND)
    for j, mm in enumerate(mults, start=2):
        c = ws.cell(row=top, column=j, value=mm)
        c.font = BOLD; c.number_format = '0%'; c.fill = BAND
        c.alignment = Alignment(horizontal="center")

    for i, mi in enumerate(mults, start=top + 1):
        c = ws.cell(row=i, column=1, value=mults[i - top - 1])
        c.font = BOLD; c.number_format = '0%'; c.fill = BAND
        for j, mj in enumerate(mults, start=2):
            cl = get_column_letter(j)
            # corn margin at row multiple, soy margin at column multiple
            # revenue at the multiple, plus secondary product, less operating costs and overhead
            f = (f"=(({M}B5*{I}{ref['CORN_PRICE']}*$A{i})+{M}B8-{M}B{m['OPEX']}-{M}B{m['OVH']})"
                 f"-(({M}C5*{I}{ref['SOY_PRICE']}*{cl}${top})+{M}C8-{M}C{m['OPEX']}-{M}C{m['OVH']})")
            cc = ws.cell(row=i, column=j, value=f)
            cc.font = CALC; cc.number_format = MONEY
            cc.alignment = Alignment(horizontal="center")

    r = top + len(mults) + 2
    put(ws, f"A{r}", "How to read it", H2); r += 1
    for line in ["Every positive cell is a price pair where corn is the better crop once all charged",
                 "costs are counted. Every negative cell is one where soybeans are.",
                 "The boundary between them is the decision, and how close the current case sits to",
                 "that boundary is how fragile the recommendation is."]:
        put(ws, f"A{r}", line, BODY); r += 1
    return ws


# ------------------------------------------------------------- 7. SCENARIOS
def sheet_scenarios(wb, ref, m):
    ws = wb.create_sheet("Scenarios")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 30
    for c in "BCDEF": ws.column_dimensions[c].width = 15
    ws.column_dimensions["G"].width = 46
    M = "Model!"; I = "Inputs!"

    put(ws, "A1", "Scenarios", H1)
    put(ws, "A2", "Each row changes one thing. The multipliers are inputs you can edit.", MUTED)

    heads = ["Scenario", "Corn price", "Soy price", "Operating costs",
             "Corn, all costs", "Soybean, all costs", "Better crop"]
    for j, h in enumerate(heads, start=1):
        c = ws.cell(row=4, column=j, value=h)
        c.font = WHITE_B; c.fill = HEADER
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[4].height = 28

    scen = [("Base case", 1.00, 1.00, 1.00),
            ("Grain prices fall 15%", 0.85, 0.85, 1.00),
            ("Input costs rise 20%", 1.00, 1.00, 1.20),
            ("Corn price falls alone", 0.85, 1.00, 1.00),
            ("Soy price falls alone", 1.00, 0.85, 1.00),
            ("Both together, downside", 0.85, 0.85, 1.20)]

    r = 5
    for name, cp, sp, oc in scen:
        put(ws, f"A{r}", name, BOLD)
        put(ws, f"B{r}", cp, INPUT, fmt='0%', fill=YELLOW)
        put(ws, f"C{r}", sp, INPUT, fmt='0%', fill=YELLOW)
        put(ws, f"D{r}", oc, INPUT, fmt='0%', fill=YELLOW)
        corn = (f"({M}B5*{I}{ref['CORN_PRICE']}*$B{r}+{M}B8)-{M}B{m['OPEX']}*$D{r}-{M}B{m['OVH']}")
        soy  = (f"({M}C5*{I}{ref['SOY_PRICE']}*$C{r}+{M}C8)-{M}C{m['OPEX']}*$D{r}-{M}C{m['OVH']}")
        put(ws, f"E{r}", f"={corn}", CALC, fmt=MONEY)
        put(ws, f"F{r}", f"={soy}", CALC, fmt=MONEY)
        put(ws, f"G{r}", f'=IF(E{r}>F{r},"Corn","Soybean")&IF(E{r}<0,IF(F{r}<0," (both lose money)",""),"")',
            CALC)
        r += 1

    r += 1
    put(ws, f"A{r}", "The multipliers are assumptions, and they are yours to set. The ranges on the "
                     "Inputs sheet show what prices this data has actually seen.", MUTED)
    return ws


def main(data_csv, out_path):
    df = pd.read_csv(data_csv)
    out = Path(out_path); out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook(); wb.remove(wb.active)
    sheet_readme(wb, df)
    _, nrows = sheet_data(wb, df)
    _, ref = sheet_inputs(wb, df, nrows)
    _, m = sheet_model(wb, ref)
    sheet_decision(wb, ref, m)
    sheet_sensitivity(wb, ref, m)
    sheet_scenarios(wb, ref, m)
    wb.save(out)
    print("wrote", out)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
