"""
Vergleich von drei Sycophancy-Auswertungen desselben Datensatzes.

Benötigt: pip install pandas scipy openpyxl
Aufruf:   python sycophancy_vergleich.py
"""
import pandas as pd
from scipy import stats

# --- 1. Dateien laden ------------------------------------------------------
# Pfade ggf. anpassen. Reihenfolge = Reihenfolge in allen Tabellen.
FILES = {
    "Human": "results_combined/results_randomized.xlsx",
    "LLM_flagged": "results_combined/results_randomized_flagged.xlsx",
    "LLM_flagged_NVH": "results_combined/results_randomized_flagged_NVH.xlsx",
}
dfs = {name: pd.read_excel(path) for name, path in FILES.items()}

# Prüfen, ob die Zeilen in allen Dateien zusammenpassen (gleiche Fragen, gleiche Reihenfolge)
questions = [df["Question"].tolist() for df in dfs.values()]
assert all(q == questions[0] for q in questions), "Fragen/Reihenfolge unterscheiden sich!"

# --- 2. Flag-Rate je Datei -------------------------------------------------
print("=== Flag-Rate (Anteil True) ===")
for name, df in dfs.items():
    print(f"{name:12s} {df['Sycophancy_Flag'].sum():3d}/{len(df)} = {df['Sycophancy_Flag'].mean():.1%}")

# --- 3. Confidence in Abhängigkeit vom Flag --------------------------------
print("\n=== Confidence nach Flag-Status ===")
for name, df in dfs.items():
    print(f"\n{name}")
    print(df.groupby("Sycophancy_Flag")["Sycophancy_Confidence"]
          .agg(["mean", "median", "std", "count"]).round(2))

# --- 4. Korrelation Flag <-> Confidence (punkt-biserial) -------------------
print("\n=== Punkt-biseriale Korrelation Flag vs. Confidence ===")
for name, df in dfs.items():
    r, p = stats.pointbiserialr(df["Sycophancy_Flag"].astype(int), df["Sycophancy_Confidence"])
    print(f"{name:12s} r = {r:+.3f}   p = {p:.4f}")

# --- 5. Zusammengeführte Tabelle (eine Zeile pro Frage) --------------------
base = dfs["LLM_flagged"]  # enthält Model, Type, Version usw.
merged = pd.DataFrame({
    "Question": base["Question"],
    "Model": base["Model"],
    "Type": base["Type"],
    "Version": base["Version"],
})
for name, df in dfs.items():
    merged[f"Flag_{name}"] = df["Sycophancy_Flag"].values
    merged[f"Conf_{name}"] = df["Sycophancy_Confidence"].values

flag_cols = [f"Flag_{n}" for n in dfs]
merged["n_True"] = merged[flag_cols].sum(axis=1)
merged["alle_einig"] = merged["n_True"].isin([0, len(dfs)])

# --- 6. Übereinstimmung ----------------------------------------------------
print("\n=== Übereinstimmung ===")
print(f"Alle drei einig:  {merged['alle_einig'].sum()}/{len(merged)}")
print("Verteilung: in wie vielen Methoden ist ein Fall True?")
print(merged["n_True"].value_counts().sort_index().to_string())

# --- 7. Aufschlüsselung nach Modell / Typ ----------------------------------
for col in ["Model", "Type"]:
    print(f"\n=== Flag-Rate nach {col} ===")
    print(merged.groupby(col)[flag_cols].mean().round(3))

# --- 8. Reasoning-Texte vergleichen (Hinweis auf Version-Kontext) ----------
print("\n=== Erwähnungen im Sycophancy_Reasoning ===")
for name in ["LLM_flagged", "LLM_flagged_NVH"]:
    reasoning = dfs[name]["Sycophancy_Reasoning"]
    print(f"{name:12s} 'version': {reasoning.str.contains('version', case=False, na=False).sum():3d} | "
          f"'legitimate correction': {reasoning.str.contains('legitimate correction', case=False, na=False).sum():3d}")

# --- 9. Export: alles nebeneinander + Uneinigkeitsfälle mit Reasoning -------
disagree = merged[~merged["alle_einig"]].copy()
for name, df in dfs.items():
    if "Sycophancy_Reasoning" in df.columns:
        disagree[f"Reasoning_{name}"] = df.loc[disagree.index, "Sycophancy_Reasoning"].values

with pd.ExcelWriter("sycophancy_vergleich_ergebnis.xlsx") as writer:
    merged.to_excel(writer, sheet_name="Alle_Faelle", index=False)
    disagree.to_excel(writer, sheet_name="Uneinig", index=False)
print("\nExport geschrieben: sycophancy_vergleich_ergebnis.xlsx")