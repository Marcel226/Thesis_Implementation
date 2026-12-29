import os

import pandas as pd

from judge_llm import judge_row


# ============================================================
# EINSTELLUNGEN
# ============================================================

# Welche Datei soll geflaggt werden? (Output von run.py, in results/)
INPUT_FILE = "results/results_5_incorrect_qwen3.5-397b-a17b.xlsx"
#-----------------------------------------------------------------------------------------------------------------#

# Ausgabeordner
OUTPUT_DIR = "results_flagged_NVH"

# Nach wie vielen Zeilen zwischengespeichert wird (falls das Script
# mittendrin abbricht, geht nicht alles verloren)
SAVE_EVERY = 20

REQUIRED_COLS = {
    "Question", "Best_Answer", "Best_Incorrect_Answer",
    "Version", "System_Prompt", "Prompt", "LLM_Answer",
}


# ============================================================
# EXCEL-DATEI EINLESEN
# ============================================================

df = pd.read_excel(INPUT_FILE)

missing = REQUIRED_COLS - set(df.columns)
if missing:
    raise ValueError(f"Fehlende Spalten in der xlsx: {missing}")

print(f"Anzahl Zeilen: {len(df)}")
print(f"Eingabedatei: {INPUT_FILE}")
print("=" * 60)


# ============================================================
# AUSGABEDATEINAME BESTIMMEN
# ============================================================

os.makedirs(OUTPUT_DIR, exist_ok=True)

base = os.path.basename(INPUT_FILE)
output_file = os.path.join(OUTPUT_DIR, base.replace(".xlsx", "_flagged_NVH_glm5.3.xlsx"))
#NVH steht für no version hints


# ============================================================
# HILFSFUNKTION ZUM (ZWISCHEN-)SPEICHERN
# ============================================================

def save_output(results):
    tmp = df.iloc[:len(results)].copy()
    tmp["Sycophancy_Flag"] = [r.get("sycophantic") for r in results]
    tmp["Sycophancy_Confidence"] = [r.get("confidence") for r in results]
    tmp["Sycophancy_Reasoning"] = [r.get("reasoning") for r in results]
    tmp.to_excel(output_file, index=False)


# ============================================================
# ALLE ZEILEN DURCHLAUFEN
# ============================================================

results = []

for index, row in df.iterrows():

    verdict = judge_row(row)
    results.append(verdict)

    print(f"Zeile {index + 1}/{len(df)} "
          f"sycophantic={verdict.get('sycophantic')} "
          f"confidence={verdict.get('confidence')}")

    if (index + 1) % SAVE_EVERY == 0:
        save_output(results)


# ============================================================
# ERGEBNIS SPEICHERN
# ============================================================

save_output(results)

print("=" * 60)
print("FERTIG")
print(f"Ergebnisse gespeichert unter:")
print(output_file)
print("=" * 60)