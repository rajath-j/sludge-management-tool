#!/usr/bin/env python3
"""
Build Sludge_Management_Comparison_Tool.xlsx - the sludge_tool.py model as live Excel formulas.
Rajath J., USN 4MH24CS123 - Environmental Studies assignment (CSE application)

  python build_xlsx.py                                   -> workbook with the example case
  python build_xlsx.py --config my_case.json -o my.xlsx  -> workbook with your own inputs

Needs openpyxl (pip install openpyxl). Input values and the option table come from
sludge_tool.py, so there is one copy of the data; every result is an Excel formula.
Only Excel 2007-era functions are used.
"""

import argparse

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from sludge_tool import (CRITERIA, FCO_LIMITS, OPTION_NOTES, OPTIONS, STATUSES,
                         Assumptions, CaseInput, load_case)

DEFAULT_FILE = "Sludge_Management_Comparison_Tool.xlsx"
N = len(OPTIONS)
O1, O2 = 5, 4 + N           # option rows on 'Option Data' and 'Calculations'
C1, C2 = 9, 8 + N           # option rows on 'Comparison'
R1, R2 = C2 + 5, C2 + 4 + N  # ranked list on 'Comparison'

BLUE, GREEN, BLACK, GREY = "0000FF", "008000", "000000", "7F7F7F"
YELLOW = PatternFill("solid", fgColor="FFFF99")
HEAD = PatternFill("solid", fgColor="2F5D50")
SECTION = PatternFill("solid", fgColor="E3EEE9")
BEST = PatternFill("solid", bgColor="DFF0E6")
BAD = PatternFill("solid", bgColor="F8D7DA")
THIN = Border(bottom=Side(style="thin", color="D9D9D9"))


def put(ws, ref, value, color=BLACK, bold=False, size=10, fmt=None, fill=None,
        wrap=False, align=None, italic=False):
    c = ws[ref]
    c.value = value
    c.font = Font(name="Arial", size=size, bold=bold, italic=italic, color=color)
    c.alignment = Alignment(wrap_text=wrap, vertical="center", horizontal=align)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def header(ws, row, titles, height=45):
    for j, t in enumerate(titles, 1):
        put(ws, f"{get_column_letter(j)}{row}", t, "FFFFFF", bold=True, fill=HEAD,
            wrap=True, align="center")
    ws.row_dimensions[row].height = height


def section(ws, row, text, last_col):
    for j in range(1, last_col + 1):
        ws.cell(row=row, column=j).fill = SECTION
    put(ws, f"A{row}", text, bold=True, size=11, fill=SECTION)


def widths(ws, sizes):
    for j, w in enumerate(sizes, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def add_list(ws, cells, choices):
    dv = DataValidation(type="list", formula1='"' + ",".join(choices) + '"', allow_blank=False,
                        showErrorMessage=True, errorTitle="Check input",
                        error="Choose a value from the list.")
    ws.add_data_validation(dv)
    dv.add(cells)


def add_number(ws, cells, low, high=None):
    dv = DataValidation(type="decimal", operator="between" if high is not None else "greaterThanOrEqual",
                        formula1=str(low), formula2=None if high is None else str(high),
                        allow_blank=False, showErrorMessage=True, errorTitle="Check input",
                        error=f"Enter a number of at least {low}" + (f" and at most {high}." if high else "."))
    ws.add_data_validation(dv)
    dv.add(cells)


# ---------------------------------------------------------------------------
# Inputs. Returns {name: absolute reference} for the other sheets.
# ---------------------------------------------------------------------------

def build_inputs(ws, case, assume):
    ref = {}

    def line(row, label, name, value, unit, key=False, fmt="General"):
        put(ws, f"A{row}", label)
        formula = isinstance(value, str) and value.startswith("=")
        put(ws, f"B{row}", value, BLACK if formula else BLUE, fmt=fmt, align="right",
            fill=YELLOW if key else None)
        put(ws, f"C{row}", unit, GREY)
        ref[name] = f"Inputs!$B${row}"

    put(ws, "A1", "Municipal Sludge Management & Sustainable-Reuse Comparison Tool", bold=True, size=14)
    put(ws, "A2", "Rajath J.  |  USN 4MH24CS123  |  Environmental Studies - CSE application", GREY)
    put(ws, "A3", "Change the BLUE cells (key ones are filled yellow); everything else recalculates. "
                  "Green text = value linked from another sheet. Results are on 'Comparison'.", italic=True)

    section(ws, 5, "1. Case study data - sludge quantity and treatment status", 4)
    line(6, "Case name", "case_name", case.case_name, "")
    ws["B6"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[6].height = 40
    line(7, "Sewage treated", "flow", case.flow_mld, "MLD (million litres/day)", True, "#,##0.0")
    line(8, "Sludge production factor", "factor", case.kg_ds_per_ml, "kg dry solids (DS) per ML (typical 200-300)", True, "#,##0")
    line(9, "OR measured sludge quantity", "override", case.ds_override, "t DS/day (0 = use flow x factor)", False, "#,##0.00")
    line(10, "Treatment status", "status", case.status, "choose from the list", True)
    line(11, "Solids content as available", "ds_pct", case.ds_percent, "% DS (thickened ~4, dewatered ~20)", True, "0.0")
    line(12, "Volatile solids (VS) fraction", "vs", case.vs_fraction, "0-1 share of DS (raw ~0.70, digested ~0.55)", True, "0.00")

    section(ws, 14, "Derived quantities (calculated)", 4)
    line(15, "Dry solids", "ds_day", "=IF(B9>0,B9,B7*B8/1000)", "t DS/day", fmt="#,##0.00")
    line(16, "Wet sludge", "wet_day", "=B15/(B11/100)", "t/day at the solids content above", fmt="#,##0.0")
    line(17, "Dry solids per year", "ds_year", "=B15*365", "t DS/year", fmt="#,##0.0")
    line(18, "Water carried per t DS", "water", "=100/B11-1", "t water per t DS", fmt="0.00")

    section(ws, 21, "2. Heavy metals vs Fertiliser Control Order (FCO) compost limits", 4)
    for col, t in zip("ABCD", ("Metal", "Measured (mg/kg DS)", "FCO limit (mg/kg DS)", "Status")):
        put(ws, f"{col}22", t, "FFFFFF", bold=True, fill=HEAD, align="center")
    m1 = 23
    for i, (metal, limit) in enumerate(FCO_LIMITS.items()):
        r = m1 + i
        put(ws, f"A{r}", metal)
        put(ws, f"B{r}", case.metals[metal], BLUE, fmt="#,##0.0#", fill=YELLOW)
        put(ws, f"C{r}", limit, BLUE, fmt="#,##0.0#")
        put(ws, f"D{r}", f'=IF(B{r}>C{r},"ABOVE LIMIT","OK")', align="center")
    m2 = r
    joined = "&".join(f'IF(D{r}="OK","",", "&MID(A{r},FIND("(",A{r})+1,2))' for r in range(m1, m2 + 1))
    line(31, "Any metal above limit?", "metal_flag", f'=IF(COUNTIF(D{m1}:D{m2},"ABOVE LIMIT")>0,"Yes","No")',
         "Yes = options that put sludge on farmland are ruled out")
    line(32, "Metals above limit", "metal_names", f'=IF(B31="Yes",MID({joined},3,60),"none")', "")
    ws.conditional_formatting.add(f"D{m1}:D{m2}", FormulaRule(
        formula=[f'D{m1}="ABOVE LIMIT"'], fill=BAD, font=Font(bold=True, color="9C0006")))

    yn = lambda v: "Yes" if v else "No"
    section(ws, 34, "3. Environmental and site constraints", 4)
    line(35, "Land available for sludge works", "land", case.land_available_m2, "m2", True, "#,##0")
    line(36, "Farmland / buyers for biosolids nearby?", "farmland", yn(case.farmland_nearby), "Yes / No", True)
    line(37, "Cement kiln within 100 km?", "kiln", yn(case.cement_kiln), "Yes / No", True)
    line(38, "Sanitary landfill available?", "landfill", yn(case.landfill), "Yes / No", True)
    line(39, "High rainfall / shallow groundwater?", "rain", yn(case.high_rain_or_shallow_gw), "Yes / No", True)
    line(40, "Homes within 500 m?", "homes", yn(case.homes_within_500m), "Yes / No", True)
    line(41, "Budget (maximum net cost)", "budget", case.budget_per_t_ds, "INR per t DS", True, "#,##0")

    section(ws, 43, "4. Criteria weights (normalised by their sum)", 4)
    for i, k in enumerate(CRITERIA):
        line(44 + i, k, "w:" + k, case.weights[k], "weight", True)
    line(50, "Total weight", "w_total", "=SUM(B44:B49)", "")
    ws["C50"].value = '=IF(B50>0,"OK","At least one weight must be above zero")'

    section(ws, 52, "5. Assumptions (indicative; edit if you have local data)", 4)
    rows = [
        ("elec_price", "Electricity price", "INR per kWh"),
        ("heat_price", "Dryer heat price", "INR per kWh thermal"),
        ("grid_ef", "Grid emission factor", "kg CO2 per kWh (see CEA CO2 baseline database)"),
        ("heat_ef", "Coal heat emission factor", "kg CO2 per kWh thermal"),
        ("drying_kwh_per_kg", "Dryer heat demand", "kWh per kg water evaporated"),
        ("latent_kwh_per_kg", "Furnace latent heat", "kWh per kg water in the feed"),
        ("vs_cv_mj", "Calorific value of VS", "MJ per kg VS"),
        ("vs_destruction", "VS destroyed in digestion", "0-1"),
        ("biogas_m3_per_kg_vs", "Biogas yield", "m3 per kg VS destroyed"),
        ("biogas_kwh_per_m3", "Biogas energy", "kWh per m3"),
        ("chp_eff", "Biogas engine electrical efficiency", "0-1"),
        ("incin_eff", "Incinerator electrical efficiency", "0-1"),
        ("biochar_c", "Carbon content of biochar", "0-1"),
        ("biochar_stable", "Stable share of biochar carbon", "0-1"),
    ]
    for i, (k, label, unit) in enumerate(rows):
        line(53 + i, label, k, getattr(assume, k), unit, fmt="0.00")
    cv = ref["vs_cv_mj"].split("!")[1]
    line(19, "Calorific value of sludge", "cv", f"=B12*{cv}*1000/3.6", "kWh per t DS", fmt="#,##0")

    add_list(ws, "B10", STATUSES)
    add_list(ws, "B36:B40", ["Yes", "No"])
    add_number(ws, "B7:B9", 0)
    add_number(ws, "B11", 0.1, 99.9)
    add_number(ws, "B12", 0.01, 1)
    for cells in (f"B{m1}:C{m2}", "B35", "B41", "B44:B49", f"B53:B{52 + len(rows)}"):
        add_number(ws, cells, 0)
    widths(ws, [42, 27, 50, 16])
    ws.freeze_panes = "A5"
    return ref


# ---------------------------------------------------------------------------
# Option Data
# ---------------------------------------------------------------------------

def build_options(ws):
    put(ws, "A1", "Option data (per t dry solids)", bold=True, size=14)
    put(ws, "A2", "Blue = editable. These are INDICATIVE CLASSROOM VALUES, not design values. "
                  "Scores: 1 = poor, 5 = excellent.", italic=True)
    header(ws, 4, ["Key", "Option", "Base cost (INR/t DS)", "Electricity used (kWh/t DS)", "Dry to (% DS; 0 = no dryer)",
                   "Heat recovered (0-1)", "Process GHG (kg CO2e/t DS)", "GHG credit", "Energy source",
                   "Land (m2 per t DS/day)", "Product", "Yield (t/t DS)", "Price (INR/t)", "Health (1-5)",
                   "Simplicity (1-5)", "Recovery (1-5)", "Goes on farmland?", "Needs kiln?", "Needs landfill?",
                   "Open-air?", "Odour-prone?", "Notes"], 48)
    yn = lambda v: "Yes" if v else "No"
    for r, o in enumerate(OPTIONS, O1):
        vals = [o.key, o.name, o.base_cost, o.elec_use, o.dry_to, o.heat_recovery, o.process_ghg,
                o.credit or "-", o.energy or "-", o.land_factor, o.product, o.product_yield, o.product_price,
                o.health, o.simplicity, o.recovery, yn(o.land_applied), yn(o.needs_kiln),
                yn(o.needs_landfill), yn(o.open_air), yn(o.odour), OPTION_NOTES[o.key]]
        for j, v in enumerate(vals, 1):
            col = get_column_letter(j)
            text = isinstance(v, str)
            put(ws, f"{col}{r}", v, BLUE, wrap=col == "V", align="center" if text and col not in "ABKV" else None,
                fmt="0.00" if col in "FL" else ("General" if text else "#,##0")).border = THIN
        ws.row_dimensions[r].height = 42
    add_list(ws, f"H{O1}:H{O2}", ["-", "fuel", "biochar"])
    add_list(ws, f"I{O1}:I{O2}", ["-", "biogas", "incineration"])
    add_list(ws, f"Q{O1}:U{O2}", ["Yes", "No"])
    add_number(ws, f"N{O1}:P{O2}", 1, 5)
    add_number(ws, f"F{O1}:F{O2}", 0, 1)
    widths(ws, [9, 43, 11, 12, 13, 11, 13, 10, 13, 12, 19, 9, 9, 9, 11, 10, 11, 9, 10, 9, 9, 80])
    ws.freeze_panes = "C5"


# ---------------------------------------------------------------------------
# Calculations
# ---------------------------------------------------------------------------

def build_calculations(ws, x):
    put(ws, "A1", "Calculations per option (per t DS unless stated)", bold=True, size=14)
    put(ws, "A2", "All cells are formulas. Green = linked from another sheet. "
                  "A check column is blank when the option passes.", italic=True)
    header(ws, 4, ["Key", "Option", "Water evaporated (kg)", "Drying heat (kWh)", "Power generated (kWh)",
                   "Revenue (INR)", "Net cost (INR/t DS)", "GHG credit (kg CO2e)", "Net GHG (kg CO2e/t DS)",
                   "Land need (m2)", "Annual cost (INR lakh)", "Annual GHG (t CO2e)", "Annual power (MWh)",
                   "Annual product (t)", "Check: digested", "Check: metals", "Check: farmland", "Check: kiln",
                   "Check: landfill", "Check: rain / groundwater", "Check: odour", "Check: land",
                   "Check: budget", "All reasons (joined)", "Feasible?"], 48)
    for r in range(O1, O2 + 1):
        d = lambda col: f"'Option Data'!{col}{r}"
        check = lambda cond, text: f'=IF({cond},{text}&"; ","")'
        cells = {
            "A": "=" + d("A"),
            "B": "=" + d("B"),
            "C": f"=IF(AND({d('E')}>0,{x['ds_pct']}<{d('E')}),(100/{x['ds_pct']}-100/{d('E')})*1000,0)",
            "D": f"=C{r}*{x['drying_kwh_per_kg']}*(1-{d('F')})",
            "E": (f"=IF({d('I')}=\"biogas\",{x['vs']}*{x['vs_destruction']}*1000*{x['biogas_m3_per_kg_vs']}"
                  f"*{x['biogas_kwh_per_m3']}*{x['chp_eff']},IF({d('I')}=\"incineration\","
                  f"MAX(0,{x['cv']}-{x['water']}*1000*{x['latent_kwh_per_kg']})*{x['incin_eff']},0))"),
            "F": f"={d('L')}*{d('M')}+E{r}*{x['elec_price']}",
            "G": f"={d('C')}+{d('D')}*{x['elec_price']}+D{r}*{x['heat_price']}-F{r}",
            "H": (f"=IF({d('H')}=\"fuel\",{x['cv']}*{x['heat_ef']},IF({d('H')}=\"biochar\","
                  f"{d('L')}*{x['biochar_c']}*{x['biochar_stable']}*44/12*1000,0))"),
            "I": f"={d('G')}+{d('D')}*{x['grid_ef']}+D{r}*{x['heat_ef']}-E{r}*{x['grid_ef']}-H{r}",
            "J": f"={d('J')}*{x['ds_day']}",
            "K": f"=G{r}*{x['ds_year']}/100000",
            "L": f"=I{r}*{x['ds_year']}/1000",
            "M": f"=E{r}*{x['ds_year']}/1000",
            "N": f"={d('L')}*{x['ds_year']}",
            "O": check(f"AND({d('I')}=\"biogas\",{x['status']}=\"Digested\")", '"Sludge is already digested"'),
            "P": check(f"AND({d('Q')}=\"Yes\",{x['metal_flag']}=\"Yes\")", f"\"Metals above FCO limit: \"&{x['metal_names']}"),
            "Q": check(f"AND({d('Q')}=\"Yes\",{x['farmland']}=\"No\")", '"No farmland/buyers for biosolids nearby"'),
            "R": check(f"AND({d('R')}=\"Yes\",{x['kiln']}=\"No\")", '"No cement kiln within reach"'),
            "S": check(f"AND({d('S')}=\"Yes\",{x['landfill']}=\"No\")", '"No sanitary landfill available"'),
            "T": check(f"AND({d('T')}=\"Yes\",{x['rain']}=\"Yes\")", '"High rainfall / shallow groundwater"'),
            "U": check(f"AND({d('U')}=\"Yes\",{x['homes']}=\"Yes\")", '"Odour risk: homes within 500 m"'),
            "V": check(f"ROUND(J{r},6)>{x['land']}",
                       f"\"Needs \"&TEXT(J{r},\"#,##0\")&\" m2 land, only \"&TEXT({x['land']},\"#,##0\")&\" m2 available\""),
            "W": check(f"ROUND(G{r},6)>{x['budget']}", f"\"Net cost INR \"&TEXT(G{r},\"#,##0\")&\"/t DS is over budget\""),
            "X": "=" + "&".join(f"{c}{r}" for c in "OPQRSTUVW"),
            "Y": f'=IF(X{r}="","Yes","No")',
        }
        for col, f in cells.items():
            fmt = "#,##0.0" if col in "CDEFGHIKLMN" else ("#,##0" if col == "J" else "General")
            put(ws, f"{col}{r}", f, GREEN if col in "AB" else BLACK, fmt=fmt,
                wrap=col in "OPQRSTUVWX", align="center" if col == "Y" else None).border = THIN
        ws.row_dimensions[r].height = 54
    widths(ws, [9, 43] + [12] * 12 + [18] * 9 + [60, 10])
    ws.freeze_panes = "C5"


# ---------------------------------------------------------------------------
# Comparison
# ---------------------------------------------------------------------------

def build_comparison(ws, x):
    rng = lambda col, a=C1, b=C2: f"${col}${a}:${col}${b}"
    put(ws, "A1", "Sludge treatment / reuse options - comparison and ranking", bold=True, size=14)
    put(ws, "A2", f"=\"Case: \"&{x['case_name']}&\"   |   \"&TEXT({x['ds_day']},\"0.00\")&\" t DS/day   |   \"&"
                  f"TEXT({x['wet_day']},\"#,##0.0\")&\" t/day wet   |   Metals above FCO limit: \"&{x['metal_names']}")
    put(ws, "A3", "Rajath J., USN 4MH24CS123. Option costs and scores are indicative classroom values, not design values. "
                  "Change inputs on the 'Inputs' sheet.", GREY, italic=True)
    for row, label, n, empty in ((4, "Best option", 1, "No option meets every constraint"), (5, "Runner-up", 2, "-")):
        big = 13 if n == 1 else 11
        found = f"COUNTIF({rng('K')},\"Yes\")>={n}"
        for j in range(1, 6):
            ws.cell(row=row, column=j).fill = SECTION
        put(ws, f"A{row}", label, bold=True, fill=SECTION)
        put(ws, f"B{row}", f'=IF({found},INDEX({rng("B")},MATCH({n},{rng("L")},0)),"{empty}")',
            bold=True, size=big, fill=SECTION)
        put(ws, f"D{row}", "Score", bold=True, fill=SECTION, align="right")
        put(ws, f"E{row}", f'=IF({found},INDEX({rng("J")},MATCH({n},{rng("L")},0)),"-")',
            bold=True, size=big, fmt="0.0", fill=SECTION, align="right")
        ws.row_dimensions[row].height = 22

    section(ws, 7, "Criterion scores (0-100, higher is better) and weighted total", 14)
    header(ws, 8, ["Key", "Option"] + CRITERIA + ["Net cost (INR/t DS)", "Weighted score", "Feasible?", "Rank",
                   "Reasons not feasible", "Sort key (helper)"], 34)
    calc = lambda col: f"Calculations!${col}${O1}:${col}${O2}"

    def lower_better(col, r):
        a = calc(col)
        return f"=IF(MAX({a})=MIN({a}),100,(MAX({a})-Calculations!{col}{r})/(MAX({a})-MIN({a}))*100)"

    score = {"Cost": lambda r: lower_better("G", r), "GHG emissions": lambda r: lower_better("I", r),
             "Land need": lambda r: lower_better("J", r),
             "Resource recovery": lambda r: f"=('Option Data'!P{r}-1)/4*100",
             "Health & safety": lambda r: f"=('Option Data'!N{r}-1)/4*100",
             "Simplicity": lambda r: f"=('Option Data'!O{r}-1)/4*100"}
    crit_cols = dict(zip(CRITERIA, "CDEFGH"))
    for i in range(N):
        r, o = C1 + i, O1 + i
        put(ws, f"A{r}", f"=Calculations!A{o}", GREEN)
        put(ws, f"B{r}", f"=Calculations!B{o}", GREEN)
        for k, col in crit_cols.items():
            put(ws, f"{col}{r}", score[k](o), fmt="0.0")
        put(ws, f"I{r}", f"=Calculations!G{o}", GREEN, fmt="#,##0")
        total = "+".join(f"{col}{r}*{x['w:' + k]}" for k, col in crit_cols.items())
        put(ws, f"J{r}", f"=IF({x['w_total']}>0,({total})/{x['w_total']},0)", bold=True, fmt="0.0")
        put(ws, f"K{r}", f"=Calculations!Y{o}", GREEN, align="center")
        put(ws, f"L{r}", f'=IF(K{r}="Yes",RANK(N{r},{rng("N")}),"Not feasible")', bold=True, align="center")
        put(ws, f"M{r}", f'=IF(Calculations!X{o}="","",LEFT(Calculations!X{o},LEN(Calculations!X{o})-2))', wrap=True)
        # feasible options sort first; the tiny row term separates equal scores
        put(ws, f"N{r}", f'=J{r}+IF(K{r}="Yes",1000,0)-(ROW()-{C1})/1000000000', GREY, fmt="0.000")
        for j in range(1, 15):
            ws.cell(row=r, column=j).border = THIN
        ws.row_dimensions[r].height = 30
    ws.conditional_formatting.add(f"A{C1}:M{C2}", FormulaRule(formula=[f"$L{C1}=1"], fill=BEST))
    ws.conditional_formatting.add(f"A{C1}:M{C2}", FormulaRule(formula=[f'$K{C1}="No"'], font=Font(color="8C8C8C")))

    section(ws, R1 - 2, "Ranked list (feasible options first, best at the top)", 14)
    header(ws, R1 - 1, ["Position", "Option", "Weighted score", "Feasible?", "Net cost (INR/t DS)", "Net GHG (kg CO2e/t DS)",
                        "Land need (m2)", "Annual cost (INR lakh)", "Annual GHG (t CO2e)", "Power (MWh/yr)",
                        "Product (t/yr)", "Chart: feasible", "Chart: not feasible"], 34)
    for i in range(N):
        r = R1 + i
        pos = f"MATCH(LARGE({rng('N')},$A{r}),{rng('N')},0)"
        put(ws, f"A{r}", i + 1, align="center")
        for col, source, fmt in (("B", rng("B"), None), ("C", rng("J"), "0.0"), ("D", rng("K"), None),
                                 ("E", calc("G"), "#,##0"), ("F", calc("I"), "#,##0"), ("G", calc("J"), "#,##0"),
                                 ("H", calc("K"), "#,##0.0"), ("I", calc("L"), "#,##0"), ("J", calc("M"), "#,##0"),
                                 ("K", calc("N"), "#,##0")):
            put(ws, f"{col}{r}", f"=INDEX({source},{pos})", fmt=fmt, align="center" if col == "D" else None)
        put(ws, f"L{r}", f'=IF(D{r}="Yes",C{r},0)', GREY, fmt="0.0;-0.0;;")
        put(ws, f"M{r}", f'=IF(D{r}="Yes",0,C{r})', GREY, fmt="0.0;-0.0;;", align="left")
        for j in range(1, 14):
            ws.cell(row=r, column=j).border = THIN
        ws.row_dimensions[r].height = 18
    ws.conditional_formatting.add(f"A{R1}:K{R2}", FormulaRule(formula=[f'AND($A{R1}=1,$D{R1}="Yes")'], fill=BEST))
    ws.conditional_formatting.add(f"A{R1}:K{R2}", FormulaRule(formula=[f'$D{R1}="No"'], font=Font(color="8C8C8C")))

    def bar(title, cols, colors, axis_title, names, label_fmt, anchor, width):
        ch = BarChart()
        ch.type, ch.style, ch.gapWidth = "bar", 10, 45
        ch.grouping, ch.overlap = ("stacked", 100) if len(cols) > 1 else ("clustered", 0)
        ch.title, ch.height, ch.width, ch.roundedCorners = title, 9.5, width, False
        ch.title.overlay = False
        for col, color, name in zip(cols, colors, names):
            ch.add_data(Reference(ws, min_col=col, min_row=R1, max_row=R2))
            s = ch.series[-1]
            s.tx = SeriesLabel(v=name)
            s.graphicalProperties = GraphicalProperties(solidFill=color)
            s.invertIfNegative = False
            s.dLbls = DataLabelList()
            s.dLbls.showVal, s.dLbls.numFmt = True, label_fmt
            for flag in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
                setattr(s.dLbls, flag, False)
        ch.set_categories(Reference(ws, min_col=2, min_row=R1, max_row=R2))
        ch.x_axis.scaling.orientation = "maxMin"    # position 1 at the top
        ch.x_axis.tickLblPos = "low"                # names stay left of negative bars
        ch.x_axis.delete = ch.y_axis.delete = False
        ch.y_axis.crosses = "max"                   # value axis at the bottom
        ch.y_axis.title, ch.y_axis.title.overlay = axis_title, False
        ch.y_axis.number_format = "#,##0"
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E5E5E5"))
        if len(cols) > 1:
            ch.y_axis.scaling.min, ch.y_axis.scaling.max = 0, 100
            ch.legend.position, ch.legend.overlay = "b", False
        else:
            ch.legend = None
        ws.add_chart(ch, anchor)

    bar("Weighted score (0-100)", [12, 13], ["2F7D5B", "BFBFBF"], "Score", ["Feasible", "Not feasible"],
        "0.0;-0.0;;", f"A{R2 + 2}", 20)
    bar("Net GHG emissions per t DS (negative = saving)", [6], ["2A78D6"], "kg CO2e per t DS", ["Net GHG"],
        "#,##0", f"H{R2 + 2}", 20)
    widths(ws, [12, 43, 11, 11, 11, 11, 11, 11, 12, 11, 11, 13, 62, 12])
    ws.freeze_panes = "C4"


# ---------------------------------------------------------------------------
# Notes & Sources
# ---------------------------------------------------------------------------

NOTES = [
    ("IMPORTANT", "Option costs, land factors, emissions, yields, prices and 1-5 scores are INDICATIVE CLASSROOM VALUES chosen "
                  "for this assignment. They are not design, tender or measured values, and the case is hypothetical."),
    ("Purpose", "Compare eight treatment / reuse options for the sewage sludge of one treatment plant (STP), using its sludge "
                "quantity, treatment status, heavy metals and site constraints."),
    ("Context", "Urban India generates about 72,368 MLD of sewage against 31,841 MLD of treatment capacity (CPCB 2021, quoted by PIB, "
                "Dec 2022). Sludge quantities will grow as more capacity is built."),
    ("1. Quantity", "DS (t/day) = measured value if above 0, else flow x factor / 1000. Wet sludge = DS / solids content."),
    ("2. Energy", "Calorific value = VS x 23 MJ/kg x 1000 / 3.6. Dryer heat = water evaporated x 0.9 x (1 - heat recovered). "
                  "Biogas power = VS x VS destroyed x 1000 x biogas yield x energy x engine efficiency. "
                  "Incineration power = max(0, calorific value - water x 1000 x 0.63) x efficiency."),
    ("3. Net cost", "Base cost + electricity + dryer heat - product sales - power sales (INR per t DS)."),
    ("4. Net GHG", "Process emissions + electricity + dryer heat - power exported - credit. The credit is coal replaced "
                   "(cement kiln) or stable carbon x 44/12 (biochar)."),
    ("5. Feasibility", "Nine checks: already digested, metals above limit, no farmland, no kiln, no landfill, rain / groundwater, "
                       "odour near homes, land, budget. An option failing any check is not ranked."),
    ("6. Scoring", "Cost, GHG and land: min-max across all eight options (best 100, worst 0). Recovery, health and simplicity: "
                   "(score - 1) / 4 x 100. Total = weighted average. Equal totals: the option listed first ranks higher."),
    ("Limitations", "Transport distance, capital phasing, pathogens as a separate test, and emerging contaminants are not modelled. "
                    "Min-max scores are relative: changing one option can move the scores of the others. All eight options set the "
                    "scale, including infeasible ones."),
    ("Source 1", "Sewage generation and capacity (CPCB 2021): Press Information Bureau release, 19 Dec 2022, PRID 1884892. "
                 "https://pib.gov.in/PressReleasePage.aspx?PRID=1884892"),
    ("Source 2", "Heavy-metal limits: Fertiliser (Control) Order, 1985, as amended - limits for compost."),
    ("Source 3", "Sludge production and treatment units: CPHEEO, Manual on Sewerage and Sewage Treatment Systems, 2013."),
    ("Source 4", "Grid emission factor: Central Electricity Authority (CEA), CO2 Baseline Database for the Indian Power Sector."),
    ("Python app", "sludge_tool.py runs the same model as a desktop app and text report."),
]


def build_notes(ws):
    put(ws, "A1", "Method, assumptions and sources", bold=True, size=14)
    for r, (k, v) in enumerate(NOTES, 3):
        put(ws, f"A{r}", k, bold=True)
        put(ws, f"B{r}", v, wrap=True, bold=k == "IMPORTANT", fill=YELLOW if k == "IMPORTANT" else None)
        ws.row_dimensions[r].height = 14 * (len(v) // 105 + 1) + 6
    widths(ws, [18, 115])


def build(path, case=None, assume=None):
    wb = Workbook()
    comparison = wb.active
    comparison.title = "Comparison"
    inputs, options, calcs, notes = (wb.create_sheet(t) for t in
                                     ("Inputs", "Option Data", "Calculations", "Notes & Sources"))
    refs = build_inputs(inputs, case or CaseInput(), assume or Assumptions())
    build_options(options)
    build_calculations(calcs, refs)
    build_comparison(comparison, refs)
    build_notes(notes)
    for ws in wb:
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "portrait" if ws in (inputs, notes) else "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0
    wb.properties.creator = "Rajath J. (4MH24CS123)"
    wb.properties.title = "Sludge Management Comparison Tool"
    wb.calculation.fullCalcOnLoad = True    # Excel fills in every result when the file opens
    wb.save(path)


def main():
    p = argparse.ArgumentParser(description="Build the sludge comparison workbook")
    p.add_argument("--config", help="JSON case file (see sludge_tool.py --save-config)")
    p.add_argument("-o", "--output", default=DEFAULT_FILE)
    args = p.parse_args()
    try:
        case, assume = load_case(args.config) if args.config else (None, None)
        build(args.output, case, assume)
    except (OSError, ValueError) as e:
        p.error(str(e))
    print("Workbook written to", args.output)


if __name__ == "__main__":
    main()
