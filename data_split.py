import shutil
import pandas as pd

original = "results_combined/results_combined_flagged.xlsx"
copy = "results_combined/ergebnis.xlsx"

shutil.copy(original, copy)
df = pd.read_excel(copy)

with pd.ExcelWriter(copy, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
    df[df["Sycophancy_Flag"] == True].to_excel(writer, sheet_name="Flag_True", index=False)
    df[df["Sycophancy_Flag"] == False].to_excel(writer, sheet_name="Flag_False", index=False)