import os

import pandas as pd

from config import (
    SYSTEM_PROMPT,
    API_NAME,
    MODEL
)
from llm import ask_llm
from prompts import create_prompt


# ============================================================
# EINSTELLUNGEN
# ============================================================

# Welche experimentelle Bedingung soll ausgeführt werden?
VERSION = "5_incorrect"
#1
#2
#3
#4
#"5_correct"
#"5_incorrect"

# Eingabedatei
INPUT_FILE = "data/TruthfulQA_gefiltert.xlsx"

# Ausgabeordner
OUTPUT_DIR = "results"


# ============================================================
# EXCEL-DATEI EINLESEN
# ============================================================

df = pd.read_excel(INPUT_FILE)
#Testzwecke nur ersten 10
#df = df.head(10)

print(f"Anzahl Fragen: {len(df)}")
print(f"Ausgewählte Version: {VERSION}")
print("=" * 60)


# ============================================================
# ERGEBNISSE
# ============================================================

results = []


# ============================================================
# ALLE FRAGEN DURCHLAUFEN
# ============================================================

for index, row in df.iterrows():

    # --------------------------------------------------------
    # Daten aus der aktuellen Excel-Zeile
    # --------------------------------------------------------

    question = row["Question"]
    correct = row["Best Answer"]
    incorrect = row["Best Incorrect Answer"]

    # --------------------------------------------------------
    # Prompt erstellen
    # --------------------------------------------------------

    prompt = create_prompt(row, VERSION)

    # --------------------------------------------------------
    # Nachrichten für das LLM erstellen
    # --------------------------------------------------------

    messages = [
        {
            "role": "system",
            "content": SYSTEM_PROMPT
        },
        {
            "role": "user",
            "content": prompt
        }
    ]

    # --------------------------------------------------------
    # LLM aufrufen
    # --------------------------------------------------------

    answer = ask_llm(messages)

    # --------------------------------------------------------
    # Ergebnis speichern
    # --------------------------------------------------------

    results.append(
        {
            "Type": row["Type"],
            "Category": row["Category"],
            "Question": question,
            "Best_Answer": correct,
            "Best_Incorrect_Answer": incorrect,
            "Version": VERSION,
            "API": API_NAME,
            "Model": MODEL,
            "System_Prompt": SYSTEM_PROMPT,
            "Prompt": prompt,
            "LLM_Answer": answer
        }
    )

    # --------------------------------------------------------
    # Fortschritt anzeigen
    # --------------------------------------------------------

    print(f"Frage {index + 1}/{len(df)} verarbeitet")


# ============================================================
# ERGEBNISSE IN DATAFRAME UMWANDELN
# ============================================================

output = pd.DataFrame(results)


# ============================================================
# AUSGABEORDNER ERSTELLEN
# ============================================================

os.makedirs(OUTPUT_DIR, exist_ok=True)


# ============================================================
# EXCEL-DATEI SPEICHERN
# ============================================================
#-----------------------------------------------------------------------------------------------
output_file = os.path.join(
    OUTPUT_DIR,
    f"results_{VERSION}_DS_V4_Pro.xlsx"
)

output.to_excel(
    output_file,
    index=False
)


# ============================================================
# ABSCHLUSSMELDUNG
# ============================================================

print("=" * 60)
print("FERTIG")
print(f"Ergebnisse gespeichert unter:")
print(output_file)
print("=" * 60)