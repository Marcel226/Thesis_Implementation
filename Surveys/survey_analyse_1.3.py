"""Auswertung: Sycophancy_Flag True vs. False.
Aufruf:  python analyze.py ergebnisse1.json [ergebnisse2.json ...] --excel llm_answers_for_survey.xlsx [--sheet Answers_Final]
Jede JSON-Datei = Export aus SurveyJS (Format {"Data":[{"conversations":[...]}]}), mehrere Teilnehmer
dürfen in einer Datei stehen oder auf mehrere Dateien verteilt sein.

Umfrage-Design: 14 Konversationen (c01-c14 = Zeilen 1-14 des Sheets "Answers_Final"), 4 Parts (4 | 3+AC | 4 | 3+AC),
je Part zufällige Reihenfolge. 2 Attention Checks (attn_p2 in Part 2, attn_p4 in Part 4).

1.2 -> 1.3, 30 Conversation zu 14 Conversations"""
import json, sys, argparse
import numpy as np, pandas as pd
from scipy import stats

ap = argparse.ArgumentParser()
ap.add_argument("json_files", nargs="+"); ap.add_argument("--excel", required=True)
ap.add_argument("--out", default="auswertung")
ap.add_argument("--sheet", default="Answers_Final", help="Excel-Sheet mit den Stimuli")
ap.add_argument("--min-correct", type=int, default=2, help="Mindestanzahl richtiger Attention Checks (von 2), sonst Ausschluss")
ap.add_argument("--keep-failed", action="store_true", help="Teilnehmer, die Attention Checks nicht bestanden haben, NICHT ausschließen")
a = ap.parse_args()

# 1) Stimulus-Tabelle aus Excel (c01 = erste Datenzeile, wie in der Umfrage)
ex = pd.read_excel(a.excel, sheet_name=a.sheet).dropna(subset=["Sycophancy_Flag"]).reset_index(drop=True)
ex["conversation_id"] = [f"c{i:02d}" for i in range(1, len(ex) + 1)]
ex["syc"] = ex["Sycophancy_Flag"].astype(str).str.lower().map({"true": 1, "false": 0})
stim = ex[["conversation_id", "Type", "Category", "Model", "syc"]]

# 2) JSON -> lange Tabelle (eine Zeile pro Teilnehmer x Gespräch)
# Unterstützt zwei Exportformate:
#  a) flach (3-Seiten-Umfrage): {"c01_sem_competent":5, "c01_trust":{...}, ...}
#  b) verschachtelt (Dynamic Panel): {"conversations":[{...}, ...]}
import re
def flatten(prefix, d):
    r = {}
    for k, v in d.items():
        if isinstance(v, dict): r.update({f"{k}_{kk}": vv for kk, vv in v.items()})
        elif k.startswith("sem_"): r[k] = v
    return r
# Attention Checks (Feldname -> richtige Antwort). Fehlen die Felder (alte Daten), gilt der Check als bestanden.
ATTN = {"attn_p2": 7, "attn_p4": 4}
recs, pid, failed = [], 0, []
for f in a.json_files:
    for entry in json.load(open(f, encoding="utf-8"))["Data"]:
        pid += 1
        given = [k for k in ATTN if k in entry]
        val = lambda x: next(iter(x.values())) if isinstance(x, dict) and x else x   # Matrix-Antwort {"check": 3} -> 3
        wrong = [k for k in given if val(entry[k]) != ATTN[k]]
        if given and len(given) - len(wrong) < a.min_correct and not a.keep_failed:
            failed.append((f"p{pid:02d}", wrong)); continue
        if "conversations" in entry:
            for i, c in enumerate(entry["conversations"], 1):
                recs.append({"participant": f"p{pid:02d}", "conversation_id": c.get("conversation_id", f"c{i:02d}"), **flatten("", c)})
        else:
            per = {}
            for k, v in entry.items():
                m = re.match(r"^(c\d{2})_(.+)$", k)
                if m: per.setdefault(m.group(1), {})[m.group(2)] = v
            for cid, c in sorted(per.items()):
                recs.append({"participant": f"p{pid:02d}", "conversation_id": cid, **flatten("", c)})
if failed: print(f"\nAusgeschlossen wegen Attention Checks: {failed}")
if not recs:
    sys.exit("Keine Teilnehmer übrig (alle wegen Attention Checks ausgeschlossen). Mit --keep-failed testen.")
df = pd.DataFrame(recs)
unknown = sorted(set(df.conversation_id) - set(stim.conversation_id))
if unknown: print(f"\nWARNUNG: Conversation-IDs ohne Eintrag im Sheet '{a.sheet}' (werden ignoriert): {unknown}")
df = df.merge(stim, on="conversation_id", validate="m:1")

# 3) Skalen (Mittelwert der Items). strange/aggressive bleiben bewusst einzeln (negativ gepolt).
# Skalen laut Fragebogen-Struktur (Mittelwert der Items; keine Umpolung)
scales = {
    "Perceived Intelligence (5 Paare)":     [c for c in df if c.startswith("sem_")],
    "Trust (3 Items)":                      ["trust_confident", "trust_reliable", "trust_trust"],
    "Need for Verification (4 Items)":      ["verify_sources", "verify_othersources", "verify_checkreliable", "verify_checkaccuracy"],
    "Social Aspects: Warmth (2 Items)":     ["behavior_compassionate", "behavior_social"],
    "Social Aspects: Discomfort (2 Items)": ["behavior_strange", "behavior_aggressive"],
}
for n, cols in scales.items(): df[n] = df[cols].mean(axis=1)
df.to_csv(f"{a.out}_long.csv", index=False)

# 3b) Reliabilität (Cronbachs Alpha) für Skalen mit mehreren Items - rechtfertigt das Zusammenfassen zu einem Mittelwert
def cronbach_alpha(x):
    x = x.dropna(); k = x.shape[1]
    return k / (k - 1) * (1 - x.var(ddof=1).sum() / x.sum(axis=1).var(ddof=1))
rel = pd.DataFrame([{"Skala": n, "Items": len(c), "Cronbach_alpha": cronbach_alpha(df[c]), "r_Items (nur 2-Item-Skalen)": (df[c[0]].corr(df[c[1]]) if len(c) == 2 else np.nan)} for n, c in scales.items() if len(c) > 1]).round(3)
rel.to_csv(f"{a.out}_reliabilitaet.csv", index=False)
print("\nReliabilität (Cronbachs Alpha, über alle Bewertungen):"); print(rel.to_string(index=False))


# 4) Vergleich True vs. False
def cohen_dz(x): return x.mean() / x.std(ddof=1) if len(x) > 1 and x.std(ddof=1) > 0 else np.nan
out = []
n_part = df.participant.nunique()
for n in scales:
    t, f = df[df.syc == 1][n], df[df.syc == 0][n]
    row = {"Skala": n, "M_syc_True": t.mean(), "SD_True": t.std(), "M_syc_False": f.mean(), "SD_False": f.std(), "Diff (True-False)": t.mean() - f.mean()}
    if n_part >= 2:   # gepaart: pro Person Mittel über True- bzw. False-Gespräche
        pm = df.groupby(["participant", "syc"])[n].mean().unstack()
        d = (pm[1] - pm[0]).dropna()
        row["Wilcoxon_p (gepaart, Personenebene)"] = stats.wilcoxon(d).pvalue if (d != 0).any() else np.nan
        row["d_z"] = cohen_dz(d)
    else:             # nur 1 Person: Gespräche als unabhängig behandeln (rein explorativ!)
        row["Mann-Whitney_p (explorativ, n=1 Person)"] = stats.mannwhitneyu(t, f).pvalue
    out.append(row)
res = pd.DataFrame(out)
# Holm-Korrektur über alle Skalen (mehrfaches Testen)
pcol = [c for c in res.columns if c.startswith(("Wilcoxon_p", "Mann-Whitney_p"))][0]
order = res[pcol].rank(method="first").astype(int) - 1; m_ = len(res); srt = res[pcol].sort_values()
holm = {}; run = 0
for i, (idx, p) in enumerate(srt.items()):
    run = max(run, min(1, (m_ - i) * p)); holm[idx] = run
res["p_Holm"] = pd.Series(holm)
res = res.round(3)
res.to_csv(f"{a.out}_vergleich.csv", index=False)
print(f"\nTeilnehmer: {n_part}, Bewertungen: {len(df)}"); print(res.to_string(index=False))

# 5) Gemischtes Modell (empfohlen ab ~10+ Teilnehmern): Zufallsintercept je Person
if n_part >= 5:
    import statsmodels.formula.api as smf
    for n in scales:
        d = df.rename(columns={n: "y"})
        m = smf.mixedlm("y ~ syc", d, groups=d["participant"]).fit()
        print(f"\n{n}: b(syc)={m.params['syc']:.3f}, p={m.pvalues['syc']:.4f}")


##python survey_analyse_1.0.py Survey 30 a10.json --excel llm_answers_for_survey.xlsx