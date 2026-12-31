# Sludge Management Comparison Tool

Environmental Studies assignment by Rajath J. (USN 4MH24CS123)

The tool takes data for a sewage treatment plant (sludge quantity, heavy-metal tests, site constraints, budget) and compares 8 ways to treat or reuse the sludge. Options that break a constraint are marked "Not feasible" with the reason. The rest are ranked by a weighted score out of 100.

## Setup

Python 3.9 or newer is needed. The app runs without any extra packages; these two add the score chart and the Excel features:

```
python3 -m pip install matplotlib openpyxl
```

Download the project and open its folder:

```
git clone https://github.com/rajath-j/sludge-management-tool.git
cd sludge-management-tool
```

Without git, use **Code > Download ZIP** on the GitHub page, unzip it, and open a terminal in that folder.

Run all commands from this folder. On Windows, type `python` instead of `python3`.

## Run the demo

```
python3 sludge_tool.py
```

The app opens with the example case (a 50 MLD plant) already filled in.

1. **Show the inputs.** Go through tabs 1 to 4: sludge data, heavy metals, environmental constraints, criteria weights.
2. **Click "Compare options".** The Results tab opens. Anaerobic digestion + land application is first with 84.7/100, and co-composting is second with 73.1. Click any row to see a note about that option.
3. **Change one input at a time**, click "Compare options" again, and put the value back before the next change:

| Change | Result | Why |
|---|---|---|
| Tab 2: Cadmium 2.5 → 8 | Incineration becomes the best option | Cadmium is over the limit of 5 mg/kg, so all four farm-use options are ruled out |
| Tab 1: Treatment status → Digested | Co-composting becomes the best option | Sludge that is already digested cannot be digested again |
| Tab 3: Budget 6000 → 10000 | Cement-kiln and pyrolysis become feasible | Both were ruled out only because of cost |

4. **Export.** Use "Export CSV" or "Export Excel" to save the results.

## If the app window is blank or does not open

On a Mac, a blank window means the app is running on the built-in Python, which has an outdated Tk (8.5). Check the version with:

```
python3 -c "import tkinter; print(tkinter.TkVersion)"
```

If it prints 8.5, use a Python with Tk 8.6 or newer, from python.org or Anaconda. With Anaconda installed in the home folder:

```
~/anaconda3/bin/python3 sludge_tool.py
```

If the window still does not open, this prints the same comparison as text in the terminal:

```
python3 sludge_tool.py --cli
```

## Other commands

| Command | What it does |
|---|---|
| `python3 sludge_tool.py --save-config my_case.json` | Saves the inputs to a file you can edit |
| `python3 sludge_tool.py --config my_case.json` | Opens the app with your own inputs |
| `python3 sludge_tool.py --cli --csv results.csv` | Prints the report and saves the results table |
| `python3 build_xlsx.py` | Rebuilds the Excel workbook, replacing the existing one (needs openpyxl) |

## Files

| File | Purpose |
|---|---|
| `sludge_tool.py` | The app and the comparison model |
| `example_case.json` | Example inputs |
| `build_xlsx.py` | Builds the Excel version of the model |
| `Sludge_Management_Comparison_Tool.xlsx` | The same comparison as an Excel workbook with live formulas |

## Note

Costs, emissions and scores are indicative planning values for a classroom comparison, not design values.
