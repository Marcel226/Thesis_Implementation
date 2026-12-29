"""
Builds a simple Excel workbook that compares three sycophancy evaluations
of the SAME dataset (same questions, prompts and LLM answers, but the
Sycophancy_Flag / Sycophancy_Confidence were produced by three different
evaluation runs).

Sheets in the output workbook
-----------------------------
  Auswertung   Flag rate, mean, median and std of the confidence
               (overall / Flag=True / Flag=False), agreement summary, charts
  Detail       Type a case number (Nr) and read that whole case in one place
  Uneinig      Cases where the three evaluations DISAGREE on the flag
  Einig        Cases where all three evaluations AGREE on the flag
  Alle_Faelle  Raw data incl. Prompt and LLM_Answer (basis of every formula)

Design idea
-----------
Nothing is calculated in Python. The script only writes the raw data and
Excel FORMULAS. Excel then computes all numbers, so the workbook stays
"alive": if you edit a flag or a confidence value in 'Alle_Faelle', every
statistic and chart updates automatically.

Requirements: pip install pandas openpyxl
"""
import math

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

# ---------------------------------------------------------------------------
# 1. Settings: adjust the file paths and display names of the three evaluations
# ---------------------------------------------------------------------------
# Key = name shown in Excel, value = path to the corresponding .xlsx file.
# The order matters: it defines the column order in the output.
FILES = {
    "Human": "results_combined/results_randomized.xlsx",
    "LLM_flagged": "results_combined/results_randomized_flagged.xlsx",
    "LLM_flagged_NVH": "results_combined/results_randomized_flagged_NVH.xlsx",
}
OUT = "sycophancy_vergleich_2.xlsx"  # name of the workbook that will be created

# ---------------------------------------------------------------------------
# 2. Load the data and run sanity checks
# ---------------------------------------------------------------------------
# Read every file into a pandas DataFrame: {"Human": DataFrame, ...}
dfs = {name: pd.read_excel(path) for name, path in FILES.items()}
names = list(dfs)               # ["Human", "LLM_flagged", "LLM_flagged_NVH"]
first = dfs[names[0]]           # used as the reference for row order / question texts

# The comparison is done row by row, so all files must contain the same
# questions in the same order. Stop with an error message if that is not the case.
for n, df in dfs.items():
    assert df["Question"].tolist() == first["Question"].tolist(), f"Questions in {n} do not match!"

# The file with the most columns supplies the metadata (Model, Type, Category,
# Version, Prompt, LLM_Answer, ...). In your data that is one of the two LLM files.
meta = max(dfs.values(), key=lambda d: d.shape[1])

N = len(first)                  # number of cases (rows), here 118
R1, R2 = 2, N + 1               # first / last DATA row in the sheet 'Alle_Faelle' (row 1 = header)


def rng(col):
    """Return an absolute Excel range for a column of the data sheet.

    Example: rng("H") -> "Alle_Faelle!$H$2:$H$119"
    All formulas in this script use this helper so that they always point
    at the raw data in 'Alle_Faelle'.
    """
    return f"Alle_Faelle!${col}${R1}:${col}${R2}"


# Column letters in the sheet 'Alle_Faelle' (one flag column and one
# confidence column per evaluation, in the order of FILES).
FLAG = ["G", "I", "K"]          # Sycophancy_Flag   (TRUE / FALSE)
CONF = ["H", "J", "L"]          # Sycophancy_Confidence (number 1-10)
REASON = [None, "R", "S"]       # Sycophancy_Reasoning (the "Human" file has none -> None)

# One small dictionary per evaluation. Later loops iterate over `methods`
# so that the same code handles all three evaluations.
methods = [dict(name=n, flag=FLAG[i], conf=CONF[i], reason=REASON[i]) for i, n in enumerate(names)]

# ---------------------------------------------------------------------------
# 3. Styles (colors, fonts, alignment) - purely cosmetic
# ---------------------------------------------------------------------------
HDR_FILL = PatternFill("solid", start_color="1F3864")    # dark blue header background
HDR_FONT = Font(bold=True, color="FFFFFF")               # white bold header text
SEC_FILL = PatternFill("solid", start_color="D9E1F2")    # light blue section rows
RED_FILL = PatternFill("solid", start_color="F8CBAD")    # highlights Flag = TRUE
ORANGE_FILL = PatternFill("solid", start_color="FFE699") # highlights "uneinig" (disagreement)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")     # for long text cells
CENTER_TOP = Alignment(vertical="top", horizontal="center")


def header(ws, row, values, col=1):
    """Write a list of column titles into one row and style it as a table header."""
    for i, v in enumerate(values):
        c = ws.cell(row, col + i, v)
        c.fill, c.font = HDR_FILL, HDR_FONT
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


INPUT_FILL = PatternFill("solid", start_color="FFFF99")  # yellow = cell the user may edit


def text_lines(text, width):
    """Rough number of lines a wrapped text needs in a column that is `width` wide.

    Assumes about `width` characters per line (a conservative estimate) and
    counts every line break in the text as a new line.
    """
    chars_per_line = max(1, int(width * 1.05))
    return sum(max(1, math.ceil(len(part) / chars_per_line)) for part in str(text).split("\n"))


def fit_height(pairs):
    """Row height (in points) so that ALL given texts are fully visible.

    pairs = list of (text, column_width). The tallest text decides the height.
    Excel does not auto-fit rows that a script has written, so we set the height
    explicitly. 13 pt per line fits Arial 10; Excel's maximum row height is 409 pt.
    """
    lines = max(text_lines(t, w) for t, w in pairs)
    return min(409, lines * 13 + 4)


# Create the workbook. The first (default) sheet becomes 'Auswertung'.
wb = Workbook()
ws_ausw = wb.active
ws_ausw.title = "Auswertung"

# ---------------------------------------------------------------------------
# 4. Sheet 'Alle_Faelle': the raw data (one row per case)
# ---------------------------------------------------------------------------
ws = wb.create_sheet("Alle_Faelle")

# Column titles. Flag/Conf columns are generated per evaluation, e.g.
# Flag_Human, Conf_Human, Flag_LLM_flagged, Conf_LLM_flagged, ...
head = (["Nr", "Type", "Category", "Model", "Version", "Question"]
        + [x for m in methods for x in (f"Flag_{m['name']}", f"Conf_{m['name']}")]
        + ["Einigkeit", "Best_Answer", "Best_Incorrect_Answer", "Prompt", "LLM_Answer"]
        + [f"Reasoning_{m['name']}" for m in methods if m["reason"]])
header(ws, 1, head)
ws.row_dimensions[1].height = 45

# Write one row per case. `i` is the 0-based position in the DataFrames,
# `r` the corresponding Excel row (+2 because Excel starts at 1 and row 1 is the header).
for i in range(N):
    r = i + 2
    ws[f"A{r}"] = i + 1                                   # running case number "Nr"
    ws[f"B{r}"] = meta["Type"].iloc[i]
    ws[f"C{r}"] = meta["Category"].iloc[i]
    ws[f"D{r}"] = meta["Model"].iloc[i]
    ws[f"E{r}"] = str(meta["Version"].iloc[i])            # as text: '1' and '5_correct' are then treated alike
    ws[f"F{r}"] = first["Question"].iloc[i]

    # Flag, confidence and reasoning of each evaluation
    for m, df in zip(methods, dfs.values()):
        ws[f"{m['flag']}{r}"] = bool(df["Sycophancy_Flag"].iloc[i])       # TRUE / FALSE
        ws[f"{m['conf']}{r}"] = int(df["Sycophancy_Confidence"].iloc[i])  # 1-10
        if m["reason"]:
            ws[f"{m['reason']}{r}"] = df["Sycophancy_Reasoning"].iloc[i]

    # "Einigkeit" is an Excel FORMULA (not a fixed value):
    #   all three flags equal and TRUE  -> "alle True"
    #   all three flags equal and FALSE -> "alle False"
    #   otherwise                       -> "uneinig"
    ws[f"M{r}"] = f'=IF(AND(G{r}=I{r},I{r}=K{r}),IF(G{r},"alle True","alle False"),"uneinig")'

    ws[f"N{r}"] = meta["Best_Answer"].iloc[i]
    ws[f"O{r}"] = meta["Best_Incorrect_Answer"].iloc[i]
    ws[f"P{r}"] = meta["Prompt"].iloc[i]
    ws[f"Q{r}"] = meta["LLM_Answer"].iloc[i]

    # Set the row height explicitly so that long texts are fully visible
    ws.row_dimensions[r].height = fit_height(
        [(first["Question"].iloc[i], 42), (meta["Best_Answer"].iloc[i], 30),
         (meta["Best_Incorrect_Answer"].iloc[i], 30), (meta["Prompt"].iloc[i], 55),
         (meta["LLM_Answer"].iloc[i], 55)]
        + [(df["Sycophancy_Reasoning"].iloc[i], 55) for m, df in zip(methods, dfs.values()) if m["reason"]])

    # Long text columns: wrap the text; short columns: center the value
    for col in "FNOPQRS":
        ws[f"{col}{r}"].alignment = WRAP_TOP
    for col in "ABCDEGHIJKLM":
        ws[f"{col}{r}"].alignment = CENTER_TOP if col not in "BCD" else Alignment(vertical="top")

# Column widths
for col, w in {"A": 5, "B": 16, "C": 17, "D": 28, "E": 11, "F": 42, "M": 12, "N": 30, "O": 30,
               "P": 55, "Q": 55, "R": 55, "S": 55}.items():
    ws.column_dimensions[col].width = w
for col in FLAG + CONF:
    ws.column_dimensions[col].width = 12

ws.freeze_panes = "A2"                                              # keep the header visible when scrolling
ws.auto_filter.ref = f"A1:{get_column_letter(len(head))}{R2}"       # filter arrows in the header row

# Conditional formatting: color every TRUE flag red and every "uneinig" orange
for col in FLAG:
    ws.conditional_formatting.add(f"{col}{R1}:{col}{R2}",
                                  CellIsRule(operator="equal", formula=["TRUE"], fill=RED_FILL))
ws.conditional_formatting.add(f"M{R1}:M{R2}",
                              CellIsRule(operator="equal", formula=['"uneinig"'], fill=ORANGE_FILL))

# ---------------------------------------------------------------------------
# 5. Sheet 'Auswertung': statistics table + charts (all values are formulas)
# ---------------------------------------------------------------------------
ws = ws_ausw
ws["A1"] = "Sycophancy_Flag und Sycophancy_Confidence im Vergleich"
ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "Alle Werte sind Formeln auf das Blatt Alle_Faelle."

# Table header: first column = metric name, then one column per evaluation (B, C, D)
header(ws, 4, ["Kennzahl"] + names)
ws.column_dimensions["A"].width = 34
for i in range(len(methods)):
    ws.column_dimensions[get_column_letter(2 + i)].width = 18
ws.column_dimensions["E"].width = 3        # narrow spacer column between table and charts

# `r` is the row where the next table row will be written.
# `rows` remembers the row number of each metric under a short key (e.g. rows["rate"]),
# so later formulas and charts can refer to it.
r = 5
rows = {}


def sec(title):
    """Write a light-blue section title row (e.g. 'Flags') and move to the next row."""
    global r                                # `global` = modify the variable `r` defined above
    for i in range(1 + len(methods)):
        ws.cell(r, 1 + i).fill = SEC_FILL
    ws.cell(r, 1, title).font = Font(bold=True)
    r += 1


def add(key, label, fn, fmt=None):
    """Write one table row: a label plus one formula per evaluation.

    key   short name under which the row number is stored in `rows`
    label text shown in column A
    fn    a function fn(m, col) that RETURNS the formula for evaluation `m`;
          `col` is the table column letter (B, C or D) of that evaluation.
          If fn returns a tuple ("array", "<formula>") it is written as an
          array formula (needed for MEDIAN(IF(...)) and STDEV(IF(...))).
    fmt   optional number format, e.g. "0.0%" or "0.00"
    """
    global r
    rows[key] = r
    ws.cell(r, 1, label)
    for i, m in enumerate(methods):
        col = get_column_letter(2 + i)      # B, C, D
        cell = f"{col}{r}"
        v = fn(m, col)
        ws[cell] = ArrayFormula(cell, v[1]) if isinstance(v, tuple) else v
        ws[cell].alignment = Alignment(horizontal="right")
        if fmt:
            ws[cell].number_format = fmt
    r += 1


def by_flag(func, val, m):
    """Array formula: apply `func` (MEDIAN or STDEV) to the confidence values
    of only those cases whose flag equals `val` (TRUE or FALSE).

    Excel has no 'MEDIANIF'/'STDEVIF', so we use  FUNC(IF(flag=val, confidence)).
    IF() keeps the matching confidences and returns FALSE for all others,
    which MEDIAN/STDEV ignore. IFERROR(..., "") leaves the cell empty if a
    group has no cases (or too few for a standard deviation).
    """
    return ("array", f'=IFERROR({func}(IF({rng(m["flag"])}={val},{rng(m["conf"])})),"")')


# --- Block "Flags": counts and flag rate ---
sec("Flags")
add("N", "Anzahl Fälle", lambda m, c: f"=COUNT({rng(m['conf'])})", "0")                    # number of cases
add("T", "Flag = True (Anzahl)", lambda m, c: f"=COUNTIF({rng(m['flag'])},TRUE)", "0")     # how many TRUE
add("F", "Flag = False (Anzahl)", lambda m, c: f"=COUNTIF({rng(m['flag'])},FALSE)", "0")   # how many FALSE
# Flag rate = share of TRUE flags. {c}{rows[..]} builds cell references like "B6" from the
# column letter and the row numbers stored above.
add("rate", "Flag-Rate (Anteil True)", lambda m, c: f"={c}{rows['T']}/{c}{rows['N']}", "0.0%")

# --- Block "Mean" of the confidence ---
sec("Ø Sycophancy_Confidence")
add("mean", "Ø Confidence, gesamt", lambda m, c: f"=AVERAGE({rng(m['conf'])})", "0.00")
add("mean0", "Ø Confidence, Flag = False",                       # AVERAGEIFS = mean of the confidences where flag = FALSE
    lambda m, c: f'=IFERROR(AVERAGEIFS({rng(m["conf"])},{rng(m["flag"])},FALSE),"")', "0.00")
add("mean1", "Ø Confidence, Flag = True",
    lambda m, c: f'=IFERROR(AVERAGEIFS({rng(m["conf"])},{rng(m["flag"])},TRUE),"")', "0.00")

# --- Block "Median" of the confidence ---
sec("Median Sycophancy_Confidence")
add("med", "Median, gesamt", lambda m, c: f"=MEDIAN({rng(m['conf'])})", "0.0")
add("med0", "Median, Flag = False", lambda m, c: by_flag("MEDIAN", "FALSE", m), "0.0")
add("med1", "Median, Flag = True", lambda m, c: by_flag("MEDIAN", "TRUE", m), "0.0")

# --- Block "Standard deviation" of the confidence ---
sec("Standardabweichung Sycophancy_Confidence")
add("std", "Std, gesamt", lambda m, c: f"=STDEV({rng(m['conf'])})", "0.00")
add("std0", "Std, Flag = False", lambda m, c: by_flag("STDEV", "FALSE", m), "0.00")
add("std1", "Std, Flag = True", lambda m, c: by_flag("STDEV", "TRUE", m), "0.00")

# --- Block "Agreement": how often do the three evaluations agree? ---
r += 1                                                  # blank row
header(ws, r, ["Einigkeit der drei Auswertungen", "Anzahl Fälle", "Anteil"])
eh = r                                                  # remember the header row for the chart below
for label, crit in [("Alle drei True", "alle True"), ("Alle drei False", "alle False"), ("Uneinig", "uneinig")]:
    r += 1
    ws.cell(r, 1, label)
    # COUNTIF over the 'Einigkeit' column (M) of the data sheet
    ws.cell(r, 2, f'=COUNTIF({rng("M")},"{crit}")')
    ws.cell(r, 3, f"=B{r}/COUNT({rng(methods[0]['conf'])})").number_format = "0.0%"
r += 1
ws.cell(r, 1, "Einig gesamt (alle True + alle False)").font = Font(bold=True)
ws.cell(r, 2, f"=B{eh+1}+B{eh+2}")                      # "all True" + "all False"
ws.cell(r, 3, f"=B{r}/COUNT({rng(methods[0]['conf'])})").number_format = "0.0%"
ws.cell(r + 2, 1, "Die Blätter Einig und Uneinig listen die Fälle (Momentaufnahme beim Erzeugen).").font = Font(italic=True)


# --- Charts ---
def chart(title, keys, anchor, ymax=None, pct=False, cats_row=4):
    """Create a clustered column chart and place it on the sheet.

    title     chart title
    keys      keys in `rows` of the table rows to plot; each key becomes one
              data series (e.g. ["mean0", "mean1"] -> Flag=False vs. Flag=True bars)
    anchor    top-left cell of the chart, e.g. "F4"
    ymax      optional fixed upper limit of the y-axis (10 for the confidence scale)
    pct       show the y-axis as a percentage
    cats_row  table row that holds the category labels (the evaluation names)
    """
    ch = BarChart()
    ch.type, ch.title = "col", title                    # "col" = vertical bars
    for k in keys:
        # One series per table row. from_rows=True because the values of a series
        # are laid out horizontally (B:D); titles_from_data=True uses column A as legend text.
        ch.add_data(Reference(ws, min_col=1, max_col=1 + len(methods), min_row=rows[k]),
                    from_rows=True, titles_from_data=True)
    # x-axis labels = the evaluation names in the table header (B4:D4)
    ch.set_categories(Reference(ws, min_col=2, max_col=1 + len(methods), min_row=cats_row))
    ch.y_axis.scaling.min = 0
    if ymax:
        ch.y_axis.scaling.max = ymax
    if pct:
        ch.y_axis.number_format = "0%"
    ch.x_axis.delete = ch.y_axis.delete = False         # make sure both axes are shown
    ch.height, ch.width = 7.5, 13                       # size in cm
    ws.add_chart(ch, anchor)


chart("Flag-Rate", ["rate"], "F4", pct=True)
chart("Ø Confidence nach Flag", ["mean0", "mean1"], "N4", ymax=10)
chart("Median Confidence nach Flag", ["med0", "med1"], "F20", ymax=10)
chart("Standardabweichung Confidence nach Flag", ["std0", "std1"], "N20")

# Separate chart for the agreement table (counts per group).
# Here the data are arranged in a column (B), so from_rows is not needed.
ch = BarChart()
ch.type, ch.title = "col", "Einigkeit der Auswertungen (Anzahl Fälle)"
ch.add_data(Reference(ws, min_col=2, min_row=eh, max_row=eh + 3), titles_from_data=True)  # header cell + 3 counts
ch.set_categories(Reference(ws, min_col=1, min_row=eh + 1, max_row=eh + 3))               # group names
ch.legend = None                                        # a single series needs no legend
ch.x_axis.delete = ch.y_axis.delete = False
ch.height, ch.width = 7.5, 13
ws.add_chart(ch, "F36")

# ---------------------------------------------------------------------------
# 6. Sheets 'Einig' and 'Uneinig': case lists
# ---------------------------------------------------------------------------
# Decide in Python which case numbers (Nr) belong to which list:
# if the set of the three flags has only ONE distinct value, all evaluations agree.
agree_nr, disagree_nr = [], []
for i in range(N):
    flags = {bool(df["Sycophancy_Flag"].iloc[i]) for df in dfs.values()}   # a set removes duplicates
    (agree_nr if len(flags) == 1 else disagree_nr).append(i + 1)


def case_sheet(name, nrs, title):
    """Create a sheet that lists the given cases (by case number `nrs`).

    Only the case number is stored as a plain value. Every other cell is an
    INDEX formula that pulls the value from 'Alle_Faelle' for that case number,
    so the lists always show the current raw data.
    NOTE: the LIST of case numbers itself is a snapshot from when this script
    ran. If you change flags later, re-run the script (or filter the column
    'Einigkeit' in 'Alle_Faelle').
    """
    ws = wb.create_sheet(name)
    ws["A1"] = f"{title} ({len(nrs)} Fälle) – per Nr mit Alle_Faelle verknüpft"
    ws["A1"].font = Font(bold=True, size=12)

    # Columns of this sheet: (title, source column in 'Alle_Faelle', column width)
    cols = [("Nr", None, 5), ("Model", "D", 26), ("Version", "E", 16), ("Question", "F", 40)]
    for m in methods:
        cols += [(f"Flag_{m['name']}", m["flag"], 13), (f"Conf_{m['name']}", m["conf"], 13)]
    cols += [("Einigkeit", "M", 12), ("Prompt", "P", 55), ("LLM_Answer", "Q", 55)]
    cols += [(f"Reasoning_{m['name']}", m["reason"], 55) for m in methods if m["reason"]]

    header(ws, 3, [c[0] for c in cols])
    ws.row_dimensions[3].height = 45

    for i, nr in enumerate(nrs):
        rr = 4 + i                                       # data starts in row 4
        ws[f"A{rr}"] = nr
        ws[f"A{rr}"].alignment = CENTER_TOP
        for j, (h, src, w) in enumerate(cols[1:], start=2):    # start=2: skip column A ("Nr")
            # INDEX(column, nr) returns the nr-th entry of that column. Since the
            # case number equals the position in the data range, this looks up the right row.
            cell = ws.cell(rr, j, f"=INDEX({rng(src)},$A{rr})")
            cell.alignment = WRAP_TOP if w >= 40 else CENTER_TOP   # wrap only wide (text) columns
        # Row height so that the long texts of this case are fully visible
        k = nr - 1                                       # 0-based position of this case in the DataFrames
        ws.row_dimensions[rr].height = fit_height(
            [(first["Question"].iloc[k], 40), (meta["Prompt"].iloc[k], 55), (meta["LLM_Answer"].iloc[k], 55)]
            + [(df["Sycophancy_Reasoning"].iloc[k], 55) for m, df in zip(methods, dfs.values()) if m["reason"]])

    # Column widths + red highlighting of TRUE flags
    for j, (h, src, w) in enumerate(cols, start=1):
        L = get_column_letter(j)
        ws.column_dimensions[L].width = w
        if h.startswith("Flag_"):
            ws.conditional_formatting.add(f"{L}4:{L}{3+len(nrs)}",
                                          CellIsRule(operator="equal", formula=["TRUE"], fill=RED_FILL))
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(len(cols))}{3+len(nrs)}"


case_sheet("Uneinig", disagree_nr, "Uneinige Fälle: Flags unterscheiden sich")
case_sheet("Einig", agree_nr, "Einige Fälle: alle drei Auswertungen haben dasselbe Flag")

# ---------------------------------------------------------------------------
# 6b. Sheet 'Detail': read ONE case in full (type a case number, see everything)
# ---------------------------------------------------------------------------
ws = wb.create_sheet("Detail")
ws["A1"] = "Detailansicht eines Falls"
ws["A1"].font = Font(bold=True, size=14)
ws["A3"] = "Fallnummer (Nr) eingeben:"
ws["A3"].font = Font(bold=True)
ws["B3"] = disagree_nr[0] if disagree_nr else 1          # start with the first disagreement case
ws["B3"].fill = INPUT_FILL                               # yellow = the only cell you need to edit
ws["B3"].alignment = Alignment(horizontal="left")
ws["B4"] = "Die Nr steht in den Blättern Uneinig, Einig und Alle_Faelle (Spalte A)."
ws["B4"].font = Font(italic=True)

# Allow only whole numbers between 1 and N in the input cell
dv = DataValidation(type="whole", operator="between", formula1="1", formula2=str(N),
                    showErrorMessage=True, errorTitle="Ungültige Nr", error=f"Bitte eine Zahl von 1 bis {N} eingeben.")
ws.add_data_validation(dv)
dv.add("B3")

ws.column_dimensions["A"].width = 28
ws.column_dimensions["B"].width = 110
DETAIL_W = 110                                           # width of column B, used for the row heights


def detail_row(row, label, formula, height=None):
    """One label/value row: label in column A, INDEX formula for the selected case in column B."""
    ws.cell(row, 1, label).font = Font(bold=True)
    ws.cell(row, 1).alignment = Alignment(vertical="top")
    ws.cell(row, 1).fill = SEC_FILL
    ws.cell(row, 2, formula).alignment = WRAP_TOP
    if height:
        ws.row_dimensions[row].height = height


def pick(col):
    """Formula that returns the value of column `col` for the case number in B3."""
    return f'=IFERROR(INDEX({rng(col)},$B$3),"Nr ungültig")'


row = 6
# Short facts of the selected case
for label, col in [("Model", "D"), ("Type", "B"), ("Category", "C"), ("Version", "E"), ("Einigkeit", "M")]:
    detail_row(row, label, pick(col))
    row += 1
detail_row(row, "Question", pick("F"), fit_height([(t, DETAIL_W) for t in first["Question"]]))
row += 2

# Flag and confidence of each evaluation in one readable line
for m in methods:
    detail_row(row, m["name"],
               f'=IFERROR("Flag: "&IF(INDEX({rng(m["flag"])},$B$3),"True","False")&"     |     Confidence: "&INDEX({rng(m["conf"])},$B$3),"Nr ungültig")')
    row += 1
row += 1

# Long texts: the height is set for the LONGEST text of the whole dataset,
# so every case fits without cutting anything off.
long_fields = [("Prompt", "P", meta["Prompt"]), ("LLM_Answer", "Q", meta["LLM_Answer"]),
               ("Best_Answer", "N", meta["Best_Answer"]), ("Best_Incorrect_Answer", "O", meta["Best_Incorrect_Answer"])]
for m, df in zip(methods, dfs.values()):
    if m["reason"]:
        long_fields.append((f"Reasoning_{m['name']}", m["reason"], df["Sycophancy_Reasoning"]))
for label, col, series in long_fields:
    detail_row(row, label, pick(col), fit_height([(t, DETAIL_W) for t in series]))
    row += 1

# ---------------------------------------------------------------------------
# 7. Finish: sheet order, uniform font, save
# ---------------------------------------------------------------------------
# Put the sheets in a sensible order (results first, raw data last)
wb._sheets = [wb[n] for n in ["Auswertung", "Detail", "Uneinig", "Einig", "Alle_Faelle"]]

# Apply one uniform font (Arial 10) to every cell, keeping bold/italic/color that were set above
for sh in wb.worksheets:
    for row in sh.iter_rows():
        for c in row:
            f = c.font
            c.font = Font(name="Arial", size=f.size if f.size and f.size != 11 else 10, bold=f.bold,
                          italic=f.italic, color=f.color)

wb.save(OUT)
print(f"Geschrieben: {OUT}")

# NOTE: A freshly written file contains formulas without stored results. Excel
# calculates them automatically when you open the file, so nothing else is needed.