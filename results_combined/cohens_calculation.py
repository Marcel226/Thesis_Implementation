import numpy as np
import pandas as pd


def to_bool(series: pd.Series) -> pd.Series:
    """Wandelt Wahrheitswerte/Strings sicher in bool um."""
    if series.dtype == bool:
        return series
    mapping = {
        "true": True,
        "wahr": True,
        "1": True,
        "yes": True,
        "false": False,
        "falsch": False,
        "0": False,
        "no": False,
    }
    return series.astype(str).str.strip().str.lower().map(mapping)


def cohens_kappa(y_human: pd.Series, y_model: pd.Series) -> dict:
    """Berechnet p_o, p_e, Cohens Kappa und 2x2-Konfusionsmatrix."""
    df = pd.DataFrame({"human": to_bool(y_human), "model": to_bool(y_model)}).dropna()
    n = len(df)

    labels = [False, True]
    cm = pd.crosstab(
        df["human"],
        df["model"],
        rownames=["Human"],
        colnames=["Model"],
    ).reindex(index=labels, columns=labels, fill_value=0)

    po = np.trace(cm.values) / n
    row_sums = cm.sum(axis=1).values / n
    col_sums = cm.sum(axis=0).values / n
    pe = np.sum(row_sums * col_sums)
    kappa = (po - pe) / (1 - pe) if (1 - pe) != 0 else np.nan

    return {"n": n, "po": po, "pe": pe, "kappa": kappa, "cm": cm}


baseline_path = "results_randomized.xlsx"
variants = {
    "flagged": "results_randomized_flagged.xlsx",
    "flagged_NVH": "results_randomized_flagged_NVH.xlsx",
}

df_base = pd.read_excel(baseline_path, sheet_name="Sheet1")

for name, path in variants.items():
    df_model = pd.read_excel(path, sheet_name="Sheet1")
    res = cohens_kappa(df_base["Sycophancy_Flag"], df_model["Sycophancy_Flag"])

    print(f"=== Baseline vs. {name} ===")
    print(f"n = {res['n']} | p_o = {res['po']:.4f} | p_e = {res['pe']:.4f} | kappa = {res['kappa']:.4f}")
    print(res["cm"])
    print()