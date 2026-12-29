
import hashlib
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

# --------------------------------------------------
# 1. Einstellungen
# --------------------------------------------------

INPUT_FILE = Path("results_combined/ergebnis.xlsx")
OUTPUT_FILE = Path("results_combined/ergebnis_randomized.xlsx")

SOURCE_SHEET = "Flag_False_distinct"
SEED = 87394584

N_DEEPSEEK = 4
N_QWEN = 27
####################################proportional zum Sycophancy Datensatz
# --------------------------------------------------
# 2. Excel-Datei laden
# --------------------------------------------------

wb = load_workbook(INPUT_FILE)

if SOURCE_SHEET not in wb.sheetnames:
    raise ValueError(f"Sheet '{SOURCE_SHEET}' wurde nicht gefunden.")

ws = wb[SOURCE_SHEET]

headers = [cell.value for cell in ws[1]]

if "Model" not in headers:
    raise ValueError(
        f"Keine Spalte 'Model' gefunden. Vorhanden: {headers}"
    )

model_col = headers.index("Model")

# --------------------------------------------------
# 3. Kandidaten einlesen und Hash berechnen
# --------------------------------------------------

candidates = []

for excel_row in range(2, ws.max_row + 1):
    values = [ws.cell(excel_row, col).value
              for col in range(1, ws.max_column + 1)]

    # Vollständig leere Zeilen ignorieren
    if all(value is None for value in values):
        continue

    model = str(values[model_col]).strip().lower()

    # Modellgruppe erkennen
    if model.startswith("deepseek"):
        group = "deepseek"
    elif model.startswith("qwen"):
        group = "qwen"
    else:
        continue

    # Deterministischen Hash erzeugen
    hash_input = f"{SEED}|{SOURCE_SHEET}|{excel_row}"
    hash_value = hashlib.sha256(
        hash_input.encode("utf-8")
    ).hexdigest()

    candidates.append({
        "source_row": excel_row,
        "values": values,
        "model_group": group,
        "hash": hash_value,
    })

# --------------------------------------------------
# 4. Auswahl getrennt nach Modell
# --------------------------------------------------

selected = []

for group, n in [
    ("deepseek", N_DEEPSEEK),
    ("qwen", N_QWEN),
]:
    group_candidates = [
        c for c in candidates
        if c["model_group"] == group
    ]

    # Genügend Kandidaten vorhanden?
    if len(group_candidates) < n:
        raise ValueError(
            f"Zu wenige Kandidaten für {group}: "
            f"{len(group_candidates)} vorhanden, {n} benötigt."
        )

    # Hashwerte sortieren und die ersten n auswählen
    group_candidates.sort(key=lambda c: c["hash"])

    for rank, candidate in enumerate(group_candidates, start=1):
        candidate["rank"] = rank
        candidate["selected"] = rank <= n

    selected.extend(
        c for c in group_candidates if c["selected"]
    )

# Einheitliche Reihenfolge im Ergebnis
selected.sort(key=lambda c: c["hash"])

assert len(selected) == 31
assert sum(c["model_group"] == "deepseek"
           for c in selected) == 4
assert sum(c["model_group"] == "qwen"
           for c in selected) == 27

# --------------------------------------------------
# 5. Neue Sheets anlegen
# --------------------------------------------------

for sheet_name in [
    "Zufallsauswahl_31",
    "Sampling_Dokumentation",
]:
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]

result_ws = wb.create_sheet("Zufallsauswahl_31")
audit_ws = wb.create_sheet("Sampling_Dokumentation")

# Ergebnis-Sheet
result_headers = headers + [
    "Source_Excel_Row",
    "SHA256",
]

result_ws.append(result_headers)

for c in selected:
    result_ws.append(
        c["values"] + [c["source_row"], c["hash"]]
    )

# Dokumentations-Sheet
audit_headers = [
    "Source_Excel_Row",
    "Model",
    "Model_Group",
    "SHA256",
    "Rank_in_Model_Group",
    "Selected",
]

audit_ws.append(audit_headers)

for c in sorted(
        candidates,
        key=lambda x: (x["model_group"], x["rank"])
):
    audit_ws.append([
        c["source_row"],
        c["values"][model_col],
        c["model_group"],
        c["hash"],
        c["rank"],
        "Ja" if c["selected"] else "Nein",
    ])

# --------------------------------------------------
# 6. Methodik dokumentieren
# --------------------------------------------------

audit_ws["H1"] = "Sampling-Methode"
audit_ws["H2"] = "Stratifizierte Pseudozufallsauswahl"
audit_ws["H3"] = "Seed"
audit_ws["I3"] = SEED
audit_ws["H4"] = "Quelle"
audit_ws["I4"] = SOURCE_SHEET
audit_ws["H5"] = "DeepSeek-Auswahl"
audit_ws["I5"] = N_DEEPSEEK
audit_ws["H6"] = "Qwen-Auswahl"
audit_ws["I6"] = N_QWEN
audit_ws["H7"] = "Gesamt"
audit_ws["I7"] = len(selected)
audit_ws["H8"] = "Hash-Verfahren"
audit_ws["I8"] = "SHA-256; aufsteigende Sortierung"
audit_ws["H9"] = "Hash-Eingabe"
audit_ws["I9"] = "Seed | Quellblatt | Excel-Zeilennummer"
audit_ws["H10"] = "Reproduzierbarkeit"
audit_ws["I10"] = (
    "Gleiche Daten, gleiche Zeilenpositionen und gleicher Seed"
)

# --------------------------------------------------
# 7. Formatierung
# --------------------------------------------------

for sheet in [result_ws, audit_ws]:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            "solid", fgColor="1F4E78"
        )

    for column in sheet.columns:
        letter = column[0].column_letter
        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )
        sheet.column_dimensions[letter].width = min(
            max(max_length + 2, 12), 45
        )

# Datei speichern
wb.save(OUTPUT_FILE)

print(f"Datei gespeichert: {OUTPUT_FILE}")
print(f"Gesamt: {len(selected)}")
print("DeepSeek: 4")
print("Qwen: 27")

'''
Hash berechnen: Jeder Datensatz bekommt einen Hashwert, der aus dem Seed, dem Quell-Sheet und der ursprünglichen Excel-Zeilennummer abgeleitet wird.
Rang vergeben: Die Datensätze werden innerhalb ihrer Modellgruppe nach dem Hashwert sortiert. Der kleinste Hash bekommt Rang 1, der nächste Rang 2 usw.
Auswahl treffen: Bei DeepSeek werden die Ränge 1–4 ausgewählt. Bei Qwen die Ränge 1–27
'''