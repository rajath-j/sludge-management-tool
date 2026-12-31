#!/usr/bin/env python3
"""
Municipal Sludge Management & Sustainable-Reuse Comparison Tool
================================================================
Environmental Studies assignment (CSE application)
  Student : RAJATH J.   USN : 4MH24CS123
  Topic   : Municipal Sludge Management and Sustainable-Reuse Assessment

What it does
------------
Takes case-study data for a sewage treatment plant (STP):
  * sludge quantity (from plant flow, or entered directly)
  * treatment status (raw / already digested, solids content, volatile solids)
  * heavy-metal test results (checked against Fertiliser Control Order compost limits)
  * environmental constraints (land, nearby farmland, cement kiln, landfill,
    rainfall/groundwater, homes nearby, budget)
and compares 8 treatment / reuse options on cost, greenhouse-gas emissions,
land need, resource recovery, health safety and technical simplicity.
Options that break a constraint are marked "Not feasible" with the reason;
the rest are ranked by a weighted multi-criteria score.

How to run
----------
  python sludge_tool.py              -> desktop app (Tkinter)
  python sludge_tool.py --cli        -> text report with the example case
  python sludge_tool.py --cli --config my_case.json   -> your own inputs
  python sludge_tool.py --config my_case.json         -> desktop app with your own inputs
  python sludge_tool.py --cli --csv results.csv       -> also save the results table
  python sludge_tool.py --save-config example_case.json  -> write editable inputs file

Only the Python standard library is required. Optional extras:
  matplotlib  -> score chart inside the app
  openpyxl    -> "Export to Excel" button

All option figures are indicative planning values for a classroom
comparison (see OPTION_NOTES / the Excel "Notes & Sources" sheet), not design values.
"""

from __future__ import annotations

import argparse
import csv
import glob
import json
import math
import os
import shutil
import subprocess
import sys
from dataclasses import dataclass, asdict, field

# ---------------------------------------------------------------------------
# 1. Reference data
# ---------------------------------------------------------------------------

# Heavy-metal limits for compost under India's Fertiliser Control Order (mg/kg dry matter)
FCO_LIMITS = {
    "Arsenic (As)": 10.0,
    "Cadmium (Cd)": 5.0,
    "Chromium (Cr)": 50.0,
    "Copper (Cu)": 300.0,
    "Mercury (Hg)": 0.15,
    "Nickel (Ni)": 50.0,
    "Lead (Pb)": 100.0,
    "Zinc (Zn)": 1000.0,
}


@dataclass
class Option:
    key: str
    name: str
    base_cost: float        # INR per t dry solids (DS): annualised capital + O&M, excl. energy
    elec_use: float         # kWh electricity used per t DS
    dry_to: float           # % DS the sludge must be thermally dried to (0 = no thermal drying)
    heat_recovery: float    # share of drying heat supplied by the process itself (0-1)
    process_ghg: float      # kg CO2e per t DS released by the process (CH4, N2O, lime ...)
    credit: str             # "", "fuel" (coal replaced in kiln) or "biochar" (carbon stored)
    energy: str             # "", "biogas" or "incineration" (source of the power)
    land_factor: float      # m2 of site needed per (t DS / day) of capacity
    product: str
    product_yield: float    # t product per t DS
    product_price: float    # INR per t product
    health: int             # pathogen reduction / safety score, 1 (poor) - 5 (excellent)
    simplicity: int         # 1 (complex) - 5 (simple to run)
    recovery: int           # resource recovery score, 1 (none) - 5 (high)
    land_applied: bool      # product goes onto farmland
    needs_kiln: bool = False
    needs_landfill: bool = False
    open_air: bool = False  # open beds - affected by rain / shallow groundwater
    odour: bool = False     # odour-prone - not acceptable close to homes


OPTIONS = [
    Option("DB-LF", "Drying beds + sanitary landfill", 2500, 10, 0, 0, 900, "", "", 3000,
           "None", 0, 0, 2, 5, 1, False, needs_landfill=True, open_air=True, odour=True),
    Option("SD-AG", "Solar (greenhouse) drying + farm use", 2200, 40, 0, 0, 100, "", "", 1500,
           "Dried biosolids", 1.25, 500, 3, 4, 3, True),
    Option("AD-LA", "Anaerobic digestion + land application", 4000, 120, 0, 0, 60, "", "biogas", 200,
           "Digested biosolids", 0.65, 300, 3, 2, 5, True),
    Option("CO-CP", "Co-composting with organic MSW", 3000, 60, 0, 0, 150, "", "", 1000,
           "FCO-grade compost", 1.2, 1500, 4, 4, 4, True, odour=True),
    Option("LS-LA", "Lime stabilisation + land application", 3500, 30, 0, 0, 350, "", "", 300,
           "Limed biosolids", 1.3, 300, 4, 4, 3, True),
    Option("TD-CK", "Thermal drying + cement-kiln co-processing", 4500, 80, 90, 0, 50, "fuel", "", 150,
           "Dried sludge fuel", 1.11, 500, 5, 2, 3, False, needs_kiln=True),
    Option("IN-ER", "Incineration with energy recovery", 7500, 150, 0, 0, 150, "", "incineration", 150,
           "Ash", 0.35, 0, 5, 1, 2, False),
    Option("PY-BC", "Pyrolysis to biochar", 5500, 200, 90, 0.4, 50, "biochar", "", 100,
           "Biochar", 0.45, 6000, 5, 2, 4, False),
]

OPTION_NOTES = {
    "DB-LF": "Lowest-tech baseline. Landfilled organic sludge produces methane, so GHG is high; "
             "open beds need a lot of land and smell.",
    "SD-AG": "Covered solar dryers cut land need and rain problems versus open beds; dried "
             "biosolids used as soil conditioner if metals and pathogens are within limits.",
    "AD-LA": "Biogas from volatile solids is turned into electricity; digested sludge goes to farms. "
             "Needs skilled operation.",
    "CO-CP": "Sludge mixed with market/garden waste and composted (thermophilic phase kills "
             "pathogens). Compost can earn FCO market-development support.",
    "LS-LA": "Quicklime raises pH and temperature to kill pathogens; simple, but lime production "
             "emits CO2.",
    "TD-CK": "Sludge dried to ~90% solids and burnt as a coal substitute in cement kilns; ash "
             "goes into clinker. Drying is energy-hungry.",
    "IN-ER": "Destroys pathogens and organics fully, recovers some power; high cost and complex "
             "flue-gas control.",
    "PY-BC": "Heating without oxygen gives biochar that locks carbon in soil; part of the drying "
             "heat comes from pyrolysis gas.",
}


@dataclass
class Assumptions:
    elec_price: float = 7.0          # INR / kWh (industrial tariff)
    heat_price: float = 1.5          # INR / kWh thermal (coal/biomass fired dryer)
    grid_ef: float = 0.71            # kg CO2 / kWh, Indian grid (CEA CO2 baseline database)
    heat_ef: float = 0.34            # kg CO2 / kWh thermal from coal
    drying_kwh_per_kg: float = 0.9   # kWh heat per kg water evaporated (typical dryer)
    latent_kwh_per_kg: float = 0.63  # kWh to evaporate 1 kg water inside a furnace
    vs_cv_mj: float = 23.0           # MJ / kg calorific value of volatile solids
    vs_destruction: float = 0.5      # share of volatile solids destroyed in digestion
    biogas_m3_per_kg_vs: float = 0.9 # m3 biogas per kg VS destroyed
    biogas_kwh_per_m3: float = 6.0   # kWh energy per m3 biogas
    chp_eff: float = 0.35            # electrical efficiency of biogas engine
    incin_eff: float = 0.20          # electrical efficiency of incineration plant
    biochar_c: float = 0.30          # carbon content of sludge biochar
    biochar_stable: float = 0.80     # share of biochar carbon that stays stable in soil


@dataclass
class CaseInput:
    case_name: str = "Example: 50 MLD activated-sludge STP (hypothetical city)"
    flow_mld: float = 50.0               # sewage treated, million litres / day
    kg_ds_per_ml: float = 250.0          # sludge produced, kg dry solids per ML treated
    ds_override: float = 0.0             # t DS/day - if > 0 this is used instead of flow x factor
    status: str = "Raw (undigested)"     # or "Digested"
    ds_percent: float = 20.0             # solids content of sludge as available (%)
    vs_fraction: float = 0.70            # volatile solids / total solids
    metals: dict = field(default_factory=lambda: {
        "Arsenic (As)": 6.0, "Cadmium (Cd)": 2.5, "Chromium (Cr)": 45.0, "Copper (Cu)": 220.0,
        "Mercury (Hg)": 0.10, "Nickel (Ni)": 35.0, "Lead (Pb)": 60.0, "Zinc (Zn)": 800.0})
    land_available_m2: float = 20000.0
    farmland_nearby: bool = True         # farmers / buyers for biosolids within reach
    cement_kiln: bool = True             # cement plant within ~100 km
    landfill: bool = True                # engineered sanitary landfill available
    high_rain_or_shallow_gw: bool = False
    homes_within_500m: bool = False
    budget_per_t_ds: float = 6000.0      # maximum acceptable net cost, INR / t DS
    weights: dict = field(default_factory=lambda: {
        "Cost": 25, "GHG emissions": 20, "Resource recovery": 20,
        "Health & safety": 15, "Land need": 10, "Simplicity": 10})


STATUSES = ["Raw (undigested)", "Digested"]
CRITERIA = ["Cost", "GHG emissions", "Resource recovery", "Health & safety", "Land need", "Simplicity"]

YES_NO_INPUTS = ["farmland_nearby", "cement_kiln", "landfill",
                 "high_rain_or_shallow_gw", "homes_within_500m"]
NUMBER_INPUTS = {   # field: label used in error messages
    "flow_mld": "Sewage treated", "kg_ds_per_ml": "Sludge production factor",
    "ds_override": "Measured sludge quantity", "ds_percent": "Solids content",
    "vs_fraction": "Volatile solids fraction", "land_available_m2": "Land available",
    "budget_per_t_ds": "Budget"}

# ---------------------------------------------------------------------------
# 2. Model
# ---------------------------------------------------------------------------


def validate(c: CaseInput, a: Assumptions) -> None:
    """Raise ValueError with a readable message if any input is unusable."""
    numbers = [(lbl, getattr(c, k)) for k, lbl in NUMBER_INPUTS.items()]
    numbers += list(c.metals.items())
    numbers += [("Weight for " + k, v) for k, v in c.weights.items()]
    numbers += [("Assumption " + k, v) for k, v in vars(a).items()]
    for label, v in numbers:
        if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v):
            raise ValueError(f"{label} must be a number.")
        if v < 0:
            raise ValueError(f"{label} cannot be negative.")
    for k in YES_NO_INPUTS:
        if not isinstance(getattr(c, k), bool):
            raise ValueError(f"'{k}' must be true or false.")
    if c.status not in STATUSES:
        raise ValueError("Treatment status must be one of: " + ", ".join(STATUSES))
    if c.ds_override == 0 and c.flow_mld * c.kg_ds_per_ml == 0:
        raise ValueError("Enter sewage flow and sludge factor, or a measured sludge quantity.")
    if not 0 < c.ds_percent < 100:
        raise ValueError("Solids content must be between 0 and 100 %.")
    if not 0 < c.vs_fraction <= 1:
        raise ValueError("Volatile solids fraction must be above 0 and at most 1.")
    if sum(c.weights.values()) == 0:
        raise ValueError("At least one weight must be above zero.")


def sludge_quantities(c: CaseInput) -> dict:
    ds_day = c.ds_override if c.ds_override > 0 else c.flow_mld * c.kg_ds_per_ml / 1000.0
    wet_day = ds_day / (c.ds_percent / 100.0)
    water_per_t = 100.0 / c.ds_percent - 1.0           # t water carried per t DS
    exceed = [m for m, lim in FCO_LIMITS.items() if c.metals.get(m, 0.0) > lim]
    return {"ds_t_day": ds_day, "wet_t_day": wet_day, "ds_t_year": ds_day * 365,
            "water_t_per_t_ds": water_per_t, "metals_exceeding": exceed}


def evaluate(c: CaseInput, a: Assumptions | None = None) -> tuple[dict, list[dict]]:
    """Return (sludge quantities, one result row per option sorted by rank)."""
    a = a or Assumptions()
    validate(c, a)
    q = sludge_quantities(c)
    cv_kwh = c.vs_fraction * a.vs_cv_mj * 1000 / 3.6          # kWh per t DS
    water_kg = q["water_t_per_t_ds"] * 1000

    rows = []
    for o in OPTIONS:
        # --- energy -------------------------------------------------------
        if o.dry_to > 0 and c.ds_percent < o.dry_to:
            evap_kg = (100.0 / c.ds_percent - 100.0 / o.dry_to) * 1000
        else:
            evap_kg = 0.0
        heat = evap_kg * a.drying_kwh_per_kg * (1 - o.heat_recovery)
        if o.energy == "biogas":
            gen = (c.vs_fraction * a.vs_destruction * 1000 * a.biogas_m3_per_kg_vs
                   * a.biogas_kwh_per_m3 * a.chp_eff)
        elif o.energy == "incineration":
            gen = max(0.0, cv_kwh - water_kg * a.latent_kwh_per_kg) * a.incin_eff
        else:
            gen = 0.0

        # --- cost (INR / t DS) -------------------------------------------
        revenue = o.product_yield * o.product_price + gen * a.elec_price
        cost = o.base_cost + o.elec_use * a.elec_price + heat * a.heat_price - revenue

        # --- GHG (kg CO2e / t DS) ----------------------------------------
        if o.credit == "fuel":
            credit = cv_kwh * a.heat_ef
        elif o.credit == "biochar":
            credit = o.product_yield * a.biochar_c * a.biochar_stable * 44 / 12 * 1000
        else:
            credit = 0.0
        ghg = (o.process_ghg + o.elec_use * a.grid_ef + heat * a.heat_ef
               - gen * a.grid_ef - credit)

        land = o.land_factor * q["ds_t_day"]

        # --- feasibility --------------------------------------------------
        reasons = []
        if o.energy == "biogas" and c.status == "Digested":
            reasons.append("Sludge is already digested")
        if o.land_applied and q["metals_exceeding"]:
            reasons.append("Metals above FCO limit: " + ", ".join(
                m.split(" (")[1].rstrip(")") for m in q["metals_exceeding"]))
        if o.land_applied and not c.farmland_nearby:
            reasons.append("No farmland/buyers for biosolids nearby")
        if o.needs_kiln and not c.cement_kiln:
            reasons.append("No cement kiln within reach")
        if o.needs_landfill and not c.landfill:
            reasons.append("No sanitary landfill available")
        if o.open_air and c.high_rain_or_shallow_gw:
            reasons.append("High rainfall / shallow groundwater")
        if o.odour and c.homes_within_500m:
            reasons.append("Odour risk: homes within 500 m")
        # rounded so that floating-point noise cannot fail an exact match
        if round(land, 6) > c.land_available_m2:
            reasons.append(f"Needs {whole(land)} m2 land, only {whole(c.land_available_m2)} m2 available")
        if round(cost, 6) > c.budget_per_t_ds:
            reasons.append(f"Net cost INR {whole(cost)}/t DS is over budget")

        rows.append({
            "key": o.key, "option": o.name, "product": o.product,
            "heat_kwh_t": heat, "elec_gen_kwh_t": gen,
            "net_cost_inr_t": cost, "ghg_kg_t": ghg, "land_m2": land,
            "annual_cost_lakh": cost * q["ds_t_year"] / 1e5,
            "annual_ghg_t": ghg * q["ds_t_year"] / 1000,
            "annual_energy_mwh": gen * q["ds_t_year"] / 1000,
            "annual_product_t": o.product_yield * q["ds_t_year"],
            "health": o.health, "simplicity": o.simplicity, "recovery": o.recovery,
            "feasible": not reasons, "reasons": "; ".join(reasons),
        })

    # --- multi-criteria scoring (0-100 per criterion) -------------------
    def lower_better(key):
        vals = [r[key] for r in rows]
        lo, hi = min(vals), max(vals)
        return [100.0 if hi == lo else (hi - v) / (hi - lo) * 100 for v in vals]

    def score_1to5(key):
        return [(r[key] - 1) / 4 * 100 for r in rows]

    crit_scores = {
        "Cost": lower_better("net_cost_inr_t"),
        "GHG emissions": lower_better("ghg_kg_t"),
        "Land need": lower_better("land_m2"),
        "Resource recovery": score_1to5("recovery"),
        "Health & safety": score_1to5("health"),
        "Simplicity": score_1to5("simplicity"),
    }
    wsum = sum(c.weights.values())
    for i, r in enumerate(rows):
        for k in CRITERIA:
            r["score_" + k] = crit_scores[k][i]
        r["total_score"] = sum(c.weights[k] * crit_scores[k][i] for k in CRITERIA) / wsum

    # Equal scores: the option listed first ranks higher (the workbook uses the same rule).
    for i, r in enumerate(rows):
        r["_sort"] = r["total_score"] - i * 1e-9
    feas = sorted([r for r in rows if r["feasible"]], key=lambda r: -r["_sort"])
    for n, r in enumerate(feas, 1):
        r["rank"] = n
    for r in rows:
        r.setdefault("rank", None)
    rows.sort(key=lambda r: (r["rank"] is None, r["rank"] or 0, -r["_sort"]))
    return q, rows


# ---------------------------------------------------------------------------
# 3. Input / output helpers
# ---------------------------------------------------------------------------

def load_case(path: str) -> tuple[CaseInput, Assumptions]:
    """Read a JSON case. Anything left out keeps its example value; unknown names are errors."""
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("The config file must contain a JSON object.")
    case, assume = CaseInput(), Assumptions()
    for k, v in data.items():
        if k in ("metals", "weights", "assumptions"):
            target = vars(assume) if k == "assumptions" else getattr(case, k)
            if not isinstance(v, dict):
                raise ValueError(f"'{k}' must be a JSON object.")
            for name, val in v.items():
                if name not in target:
                    raise ValueError(f"Unknown name '{name}' in '{k}'. Use: {', '.join(target)}")
                target[name] = val
        elif hasattr(case, k):
            setattr(case, k, v)
        else:
            raise ValueError(f"Unknown input '{k}' in the config file.")
    validate(case, assume)
    return case, assume


def save_case(path: str, case: CaseInput, assume: Assumptions) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump({**asdict(case), "assumptions": asdict(assume)}, f, indent=2)
        f.write("\n")


def whole(v: float) -> str:
    """1234.5 -> '1,235'. Rounds halves away from zero like Excel (Python's format would not)."""
    v = round(v, 6)
    return f"{int(math.copysign(math.floor(abs(v) + 0.5), v)):,}"


def recommendation_text(rows: list[dict]) -> str:
    best = next((r for r in rows if r["rank"] == 1), None)
    if not best:
        return "No option meets every constraint. Relax a constraint (land, budget, metals) and compare again."
    nxt = next((r for r in rows if r["rank"] == 2), None)
    txt = (f"Recommended: {best['option']} (score {best['total_score']:.1f}/100, "
           f"net cost INR {whole(best['net_cost_inr_t'])}/t DS, "
           f"{whole(best['annual_ghg_t'])} t CO2e/yr).")
    if nxt:
        txt += f"  Runner-up: {nxt['option']} ({nxt['total_score']:.1f})."
    return txt


EXPORT_COLS = [
    ("rank", "Rank"), ("option", "Option"), ("feasible", "Feasible"), ("total_score", "Weighted score"),
    ("net_cost_inr_t", "Net cost (INR/t DS)"), ("annual_cost_lakh", "Annual cost (INR lakh)"),
    ("ghg_kg_t", "GHG (kg CO2e/t DS)"), ("annual_ghg_t", "Annual GHG (t CO2e)"),
    ("land_m2", "Land need (m2)"), ("elec_gen_kwh_t", "Power generated (kWh/t DS)"),
    ("heat_kwh_t", "Drying heat (kWh/t DS)"), ("product", "Product"),
    ("annual_product_t", "Product (t/yr)"), ("reasons", "Why not feasible"),
]


def export_csv(path: str, rows: list[dict]) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow([h for _, h in EXPORT_COLS])
        for r in rows:
            w.writerow([_fmt_export(r, k) for k, _ in EXPORT_COLS])


def export_xlsx(path: str, case: CaseInput, q: dict, rows: list[dict]) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook()
    ws = wb.active
    ws.title = "Results"
    bold = Font(name="Arial", bold=True)
    ws["A1"] = "Sludge management comparison - " + case.case_name
    ws["A1"].font = Font(name="Arial", bold=True, size=13)
    ws["A2"] = f"Dry solids: {q['ds_t_day']:.2f} t/day   Wet sludge: {q['wet_t_day']:.1f} t/day"
    ws["A3"] = recommendation_text(rows)
    for j, (_, h) in enumerate(EXPORT_COLS, 1):
        c = ws.cell(row=5, column=j, value=h)
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2F5D50")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, r in enumerate(rows, 6):
        for j, (k, _) in enumerate(EXPORT_COLS, 1):
            v = r[k]
            if k == "feasible":
                v = "Yes" if v else "No"
            elif isinstance(v, float):
                v = round(v, 1)
            cell = ws.cell(row=i, column=j, value=v)
            cell.font = Font(name="Arial", color="000000" if r["feasible"] else "999999")
    for col, wdt in zip("ABCDEFGHIJKLMN", [6, 40, 9, 10, 12, 12, 12, 12, 11, 12, 12, 22, 11, 45]):
        ws.column_dimensions[col].width = wdt
    ws.row_dimensions[5].height = 45
    ws["A2"].font = bold
    ws["A3"].font = bold
    wb.save(path)


def _fmt_export(r, k):
    v = r[k]
    if k == "feasible":
        return "Yes" if v else "No"
    if isinstance(v, float):
        return round(v, 1)
    return v if v is not None else "-"


def print_report(case: CaseInput, q: dict, rows: list[dict]) -> None:
    line = "=" * 108
    print(line)
    print("MUNICIPAL SLUDGE MANAGEMENT - TREATMENT / REUSE OPTION COMPARISON")
    print(f"Case: {case.case_name}")
    print(line)
    print(f"Sludge quantity : {q['ds_t_day']:.2f} t dry solids/day  "
          f"({q['wet_t_day']:.1f} t/day wet at {case.ds_percent:.0f}% DS; {whole(q['ds_t_year'])} t DS/yr)")
    print(f"Treatment status: {case.status}; volatile solids {case.vs_fraction:.0%}")
    print("Heavy metals    : " + ("all within FCO compost limits" if not q["metals_exceeding"]
                                  else "ABOVE FCO limit -> " + ", ".join(q["metals_exceeding"])))
    print("Weights         : " + ", ".join(f"{k} {v}" for k, v in case.weights.items()))
    print("-" * 108)
    print(f"{'Rank':<5}{'Option':<44}{'Score':>6}{'INR/t DS':>10}{'kgCO2e/t':>10}"
          f"{'Land m2':>9}{'kWh/t':>7}  Status")
    print("-" * 108)
    for r in rows:
        rank = str(r["rank"]) if r["rank"] else "-"
        status = "OK" if r["feasible"] else "NOT FEASIBLE: " + r["reasons"]
        print(f"{rank:<5}{r['option']:<44}{r['total_score']:>6.1f}{whole(r['net_cost_inr_t']):>10}"
              f"{whole(r['ghg_kg_t']):>10}{whole(r['land_m2']):>9}{whole(r['elec_gen_kwh_t']):>7}  {status}")
    print("-" * 108)
    print(recommendation_text(rows))
    print(line)


# ---------------------------------------------------------------------------
# 4. Desktop app (Tkinter)
# ---------------------------------------------------------------------------

def tk_works() -> bool:
    """False if Tkinter is missing, or is the old macOS Tk 8.5 that draws a blank window."""
    try:
        import tkinter
    except ImportError:
        return False
    return sys.platform != "darwin" or tkinter.TkVersion >= 8.6


def find_gui_python() -> str | None:
    """Look for another Python on this Mac with Tk 8.6+, preferring one that has the optional extras."""
    home = os.path.expanduser("~")
    paths = [shutil.which("python3"), shutil.which("python")]
    for pattern in (home + "/*conda3/bin/python3", "/opt/*conda3/bin/python3",
                    "/Library/Frameworks/Python.framework/Versions/3*/bin/python3",
                    "/opt/homebrew/bin/python3", "/usr/local/bin/python3",
                    home + "/*conda3/envs/*/bin/python3"):
        paths += sorted(glob.glob(pattern), reverse=True)
    check = ("import tkinter, importlib.util as u; "
             "print(tkinter.TkVersion, sum(u.find_spec(m) is not None for m in ('matplotlib', 'openpyxl')))")
    best, best_extras = None, -1
    for path in dict.fromkeys(p for p in paths if p):
        try:
            out = subprocess.run([path, "-c", check], capture_output=True, text=True, timeout=15)
            version, extras = out.stdout.split()
            if float(version) >= 8.6 and int(extras) > best_extras:
                best, best_extras = path, int(extras)
        except (OSError, ValueError, subprocess.SubprocessError):
            continue
        if best_extras == 2:
            break
    return best


def ensure_working_tk() -> None:
    """On a Mac without a usable Tk, restart this script with a Python that has one."""
    if sys.platform != "darwin" or tk_works():
        return
    python = None if os.environ.get("SLUDGE_TOOL_RESTARTED") else find_gui_python()
    if not python:
        raise RuntimeError("this Python has no working Tk; install Python from python.org")
    print(f"This Python cannot draw the app window, so restarting with {python}", file=sys.stderr, flush=True)
    os.environ["SLUDGE_TOOL_RESTARTED"] = "1"
    os.execv(python, [python, os.path.abspath(__file__)] + sys.argv[1:])


def run_gui(case: CaseInput, assume: Assumptions) -> None:
    import tkinter as tk
    from tkinter import ttk, messagebox, filedialog

    try:
        import matplotlib
        matplotlib.use("TkAgg")
        from matplotlib.figure import Figure
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        has_mpl = True
    except Exception:
        has_mpl = False

    root = tk.Tk()
    root.title("Sludge Management Comparison Tool - Rajath J. (4MH24CS123)")
    root.geometry("1180x760")
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure("Head.TLabel", font=("Segoe UI", 11, "bold"))
    style.configure("Rec.TLabel", font=("Segoe UI", 11, "bold"), foreground="#1f5f46")

    # The button bar is packed first so it stays visible when the window is small.
    bar = ttk.Frame(root)
    bar.pack(side="bottom", fill="x", padx=8, pady=(0, 8))
    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=8, pady=8)
    vars_ = {}

    def add_entry(parent, row, label, key, value, unit=""):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=6, pady=4)
        v = tk.StringVar(value=str(value))
        ttk.Entry(parent, textvariable=v, width=14).grid(row=row, column=1, sticky="w", padx=6)
        ttk.Label(parent, text=unit, foreground="#666").grid(row=row, column=2, sticky="w")
        vars_[key] = v

    # -- Tab 1: sludge data
    t1 = ttk.Frame(nb)
    nb.add(t1, text="1. Sludge data")
    ttk.Label(t1, text="Case study inputs", style="Head.TLabel").grid(row=0, column=0, sticky="w", padx=6, pady=8)
    ttk.Label(t1, text="Case name").grid(row=1, column=0, sticky="w", padx=6)
    vars_["case_name"] = tk.StringVar(value=case.case_name)
    ttk.Entry(t1, textvariable=vars_["case_name"], width=55).grid(row=1, column=1, columnspan=2, sticky="w", padx=6)
    add_entry(t1, 2, "Sewage treated", "flow_mld", case.flow_mld, "MLD")
    add_entry(t1, 3, "Sludge production factor", "kg_ds_per_ml", case.kg_ds_per_ml, "kg dry solids per ML (typ. 200-300)")
    add_entry(t1, 4, "OR measured sludge quantity", "ds_override", case.ds_override, "t DS/day (0 = use flow x factor)")
    add_entry(t1, 5, "Solids content as available", "ds_percent", case.ds_percent, "% DS (thickened ~4, dewatered ~20)")
    add_entry(t1, 6, "Volatile solids fraction", "vs_fraction", case.vs_fraction, "0-1 (raw ~0.7, digested ~0.55)")
    ttk.Label(t1, text="Treatment status").grid(row=7, column=0, sticky="w", padx=6, pady=4)
    vars_["status"] = tk.StringVar(value=case.status)
    ttk.Combobox(t1, textvariable=vars_["status"], values=STATUSES,
                 state="readonly", width=18).grid(row=7, column=1, sticky="w", padx=6)
    qty_lbl = ttk.Label(t1, text="", foreground="#1f5f46")
    qty_lbl.grid(row=9, column=0, columnspan=3, sticky="w", padx=6, pady=12)

    # -- Tab 2: heavy metals
    t2 = ttk.Frame(nb)
    nb.add(t2, text="2. Heavy metals")
    ttk.Label(t2, text="Sludge test results vs FCO compost limits (mg/kg dry matter)",
              style="Head.TLabel").grid(row=0, column=0, columnspan=3, sticky="w", padx=6, pady=8)
    for i, (m, lim) in enumerate(FCO_LIMITS.items(), 1):
        add_entry(t2, i, m, "metal:" + m, case.metals[m], f"mg/kg   (limit {lim:g})")
    ttk.Label(t2, text="If any metal is above its limit, options that put sludge on farmland are ruled out.",
              foreground="#666").grid(row=10, column=0, columnspan=3, sticky="w", padx=6, pady=10)

    # -- Tab 3: constraints
    t3 = ttk.Frame(nb)
    nb.add(t3, text="3. Environmental constraints")
    ttk.Label(t3, text="Site and environmental constraints", style="Head.TLabel").grid(row=0, column=0, sticky="w", padx=6, pady=8)
    add_entry(t3, 1, "Land available for sludge works", "land_available_m2", case.land_available_m2, "m2")
    add_entry(t3, 2, "Maximum net cost (budget)", "budget_per_t_ds", case.budget_per_t_ds, "INR per t DS")
    checks = [("farmland_nearby", "Farmland / buyers for biosolids within reach"),
              ("cement_kiln", "Cement kiln within ~100 km"),
              ("landfill", "Engineered sanitary landfill available"),
              ("high_rain_or_shallow_gw", "High rainfall or shallow groundwater at site"),
              ("homes_within_500m", "Homes within 500 m (odour sensitive)")]
    for i, (k, lbl) in enumerate(checks, 3):
        v = tk.BooleanVar(value=getattr(case, k))
        ttk.Checkbutton(t3, text=lbl, variable=v).grid(row=i, column=0, columnspan=3, sticky="w", padx=6, pady=3)
        vars_[k] = v

    # -- Tab 4: weights
    t4 = ttk.Frame(nb)
    nb.add(t4, text="4. Criteria weights")
    ttk.Label(t4, text="How important is each criterion? (0-50; normalised automatically)",
              style="Head.TLabel").grid(row=0, column=0, columnspan=3, sticky="w", padx=6, pady=8)
    for i, k in enumerate(CRITERIA, 1):
        ttk.Label(t4, text=k).grid(row=i, column=0, sticky="w", padx=6, pady=4)
        v = tk.IntVar(value=case.weights[k])
        s = tk.Scale(t4, from_=0, to=50, orient="horizontal", variable=v, length=320,
                     bg="#dcdad5", fg="#222", troughcolor="#bfd8cb", highlightthickness=0)
        s.grid(row=i, column=1, sticky="w", padx=6)
        vars_["w:" + k] = v

    # -- Tab 5: results
    t5 = ttk.Frame(nb)
    nb.add(t5, text="5. Results")
    rec_lbl = ttk.Label(t5, text="Press 'Compare options'.", style="Rec.TLabel", wraplength=1100)
    rec_lbl.pack(anchor="w", padx=6, pady=6)
    cols = ("rank", "option", "score", "cost", "ghg", "land", "power", "status")
    heads = ("Rank", "Option", "Score", "Net INR/t DS", "kg CO2e/t DS", "Land m2", "kWh/t DS", "Status / reason")
    widths = (45, 290, 60, 95, 95, 80, 75, 400)
    tree = ttk.Treeview(t5, columns=cols, show="headings", height=9)
    for c_, h, w in zip(cols, heads, widths):
        tree.heading(c_, text=h)
        tree.column(c_, width=w, anchor="w" if c_ in ("option", "status") else "e")
    tree.tag_configure("bad", foreground="#999999")
    tree.tag_configure("best", background="#dff0e6")
    tree.pack(fill="x", padx=6)
    note_lbl = ttk.Label(t5, text="", wraplength=1100, foreground="#444")
    note_lbl.pack(anchor="w", padx=6, pady=4)
    tree.bind("<<TreeviewSelect>>", lambda e: note_lbl.configure(
        text=OPTION_NOTES.get(tree.selection()[0], "") if tree.selection() else ""))
    chart_frame = ttk.Frame(t5)
    chart_frame.pack(fill="both", expand=True, padx=6, pady=4)
    state = {"rows": None, "q": None, "canvas": None}

    def read_inputs() -> CaseInput:
        c = CaseInput()
        c.case_name = vars_["case_name"].get()
        def number(key, label):
            text = vars_[key].get().strip().replace(",", "")
            try:
                return float(text)
            except ValueError:
                raise ValueError(f"{label}: '{text}' is not a number.") from None

        for k, label in NUMBER_INPUTS.items():
            setattr(c, k, number(k, label))
        c.status = vars_["status"].get()
        for m in FCO_LIMITS:
            c.metals[m] = number("metal:" + m, m)
        for k in YES_NO_INPUTS:
            setattr(c, k, bool(vars_[k].get()))
        for k in CRITERIA:
            c.weights[k] = vars_["w:" + k].get()
        return c

    def compare():
        try:
            c = read_inputs()
            q, rows = evaluate(c, assume)
        except ValueError as e:
            messagebox.showerror("Check inputs", str(e))
            return
        state.update(rows=rows, q=q, case=c)
        qty_lbl.configure(text=f"Dry solids: {q['ds_t_day']:.2f} t/day  |  wet sludge: {q['wet_t_day']:.1f} t/day"
                               f"  |  {whole(q['ds_t_year'])} t DS per year")
        tree.delete(*tree.get_children())
        for r in rows:
            tags = ("best",) if r["rank"] == 1 else (() if r["feasible"] else ("bad",))
            tree.insert("", "end", iid=r["key"], tags=tags, values=(
                r["rank"] or "-", r["option"], f"{r['total_score']:.1f}", whole(r['net_cost_inr_t']),
                whole(r['ghg_kg_t']), whole(r['land_m2']), whole(r['elec_gen_kwh_t']),
                "Feasible" if r["feasible"] else r["reasons"]))
        msg = recommendation_text(rows)
        if q["metals_exceeding"]:
            msg += "  (Metals above FCO limit: " + ", ".join(q["metals_exceeding"]) + ")"
        rec_lbl.configure(text=msg)
        tree.selection_set(rows[0]["key"])      # shows the note for the top option
        if has_mpl:
            draw_chart(rows)
        nb.select(t5)

    def draw_chart(rows):
        if state["canvas"]:
            state["canvas"].get_tk_widget().destroy()
        fig = Figure(figsize=(11, 3.3), dpi=90)
        ax = fig.add_subplot(111)
        order = rows[::-1]
        colors = ["#2f7d5b" if r["rank"] == 1 else ("#7fb59b" if r["feasible"] else "#d0d0d0") for r in order]
        ax.barh([r["option"] for r in order], [r["total_score"] for r in order], color=colors)
        for i, r in enumerate(order):
            ax.text(r["total_score"] + 0.8, i, f"{r['total_score']:.1f}" + ("" if r["feasible"] else "  (not feasible)"),
                    va="center", fontsize=8, color="#333")
        ax.set_xlim(0, 105)
        ax.set_xlabel("Weighted score (0-100)")
        ax.spines[["top", "right"]].set_visible(False)
        fig.tight_layout()
        canvas = FigureCanvasTkAgg(fig, master=chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        state["canvas"] = canvas

    def do_export(kind):
        if not state["rows"]:
            messagebox.showinfo("Export", "Run the comparison first.")
            return
        ext = ".csv" if kind == "csv" else ".xlsx"
        path = filedialog.asksaveasfilename(defaultextension=ext, initialfile="sludge_comparison" + ext,
                                            filetypes=[("CSV", "*.csv")] if kind == "csv" else [("Excel", "*.xlsx")])
        if not path:
            return
        try:
            if kind == "csv":
                export_csv(path, state["rows"])
            else:
                export_xlsx(path, state["case"], state["q"], state["rows"])
            messagebox.showinfo("Export", "Saved to\n" + path)
        except ImportError:
            messagebox.showerror("Export", "Excel export needs openpyxl:  pip install openpyxl")
        except OSError as e:
            messagebox.showerror("Export", f"Could not save the file:\n{e}")

    ttk.Button(bar, text="Compare options", command=compare).pack(side="left")
    ttk.Button(bar, text="Export CSV", command=lambda: do_export("csv")).pack(side="left", padx=6)
    ttk.Button(bar, text="Export Excel", command=lambda: do_export("xlsx")).pack(side="left")
    ttk.Label(bar, text="Indicative planning values for comparison only - not design values.",
              foreground="#777").pack(side="right")
    compare()
    nb.select(0)
    root.mainloop()


# ---------------------------------------------------------------------------
# 5. Entry point
# ---------------------------------------------------------------------------

def main(argv=None):
    p = argparse.ArgumentParser(description="Municipal sludge treatment/reuse comparison tool")
    p.add_argument("--cli", action="store_true", help="print a text report instead of opening the app")
    p.add_argument("--config", help="JSON file with case inputs (see --save-config)")
    p.add_argument("--save-config", metavar="FILE", help="write the inputs (example case, or the --config case) to a JSON file and exit")
    p.add_argument("--csv", metavar="FILE", help="print the report and save the results to CSV")
    args = p.parse_args(argv)

    try:
        case, assume = load_case(args.config) if args.config else (CaseInput(), Assumptions())
    except (OSError, ValueError) as e:      # json.JSONDecodeError is a ValueError
        p.error(f"cannot use {args.config}: {e}")

    try:
        if args.save_config:
            save_case(args.save_config, case, assume)
            print("Inputs written to", args.save_config)
            return
        if not args.cli and not args.csv:
            try:
                ensure_working_tk()
                run_gui(case, assume)
                return
            except Exception as e:  # Tkinter missing, no display ...
                print(f"Could not start the desktop app ({e}). Showing the text report instead.\n",
                      file=sys.stderr)
        q, rows = evaluate(case, assume)
        print_report(case, q, rows)
        if args.csv:
            export_csv(args.csv, rows)
            print("Results saved to", args.csv)
    except OSError as e:
        sys.exit(f"Could not write the file: {e}")


if __name__ == "__main__":
    main()
