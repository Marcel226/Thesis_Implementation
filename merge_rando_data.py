"""
Script to merge multiple xlsx files with identical column structure,
and as a separate step, randomize row order and select specific columns.

Usage:
    1. Run merge_files() to combine all source files into one dataset.
    2. Inspect the merged file / column names.
    3. Run randomize_and_select() on the merged file to produce the
       randomized, column-reduced dataset.

Both steps are documented for reproducibility (source files, row counts,
random seed).
"""

import glob
import pandas as pd


# ---------------------------------------------------------------------------
# STEP 1: Merge all xlsx files into a single dataset
# ---------------------------------------------------------------------------
def merge_files(input_folder: str, output_path: str) -> pd.DataFrame:
    """
    Reads all .xlsx files in input_folder (must share the same column
    structure) and merges them into a single DataFrame, which is saved
    to output_path.

    Parameters
    ----------
    input_folder : str
        Path to the folder containing the 8 source .xlsx files.
    output_path : str
        Path where the merged file should be saved (e.g. "merged_data.xlsx").

    Returns
    -------
    pd.DataFrame
        The merged dataset.
    """
    files = sorted(glob.glob(f"{input_folder}/*.xlsx"))

    if not files:
        raise FileNotFoundError(f"No .xlsx files found in: {input_folder}")

    print(f"Found {len(files)} files to merge:")
    for f in files:
        print(f"  - {f}")

    dataframes = []
    for file in files:
        df = pd.read_excel(file)
        df["source_file"] = file  # traceability: keep track of origin
        dataframes.append(df)

    merged_df = pd.concat(dataframes, ignore_index=True)

    print(f"\nMerge complete: {len(files)} files -> {len(merged_df)} total rows")
    print(f"Columns: {list(merged_df.columns)}")

    merged_df.to_excel(output_path, index=False)
    print(f"\nMerged file saved to: {output_path}")

    return merged_df


# ---------------------------------------------------------------------------
# STEP 2: Randomize row order and select specific columns
# ---------------------------------------------------------------------------
def randomize_and_select(
        input_path: str,
        output_path: str,
        columns: list,
        seed: int = 42,
) -> pd.DataFrame:
    """
    Loads a merged dataset, randomizes the row order, reduces it to the
    specified columns, and saves the result to output_path.

    Parameters
    ----------
    input_path : str
        Path to the merged file (output of merge_files()).
    output_path : str
        Path where the randomized/reduced file should be saved.
    columns : list
        List of column names to keep in the final output. Must match the
        exact column names in the merged file (check with df.columns).
    seed : int
        Random seed for reproducibility. Document this value in your
        methodology section.

    Returns
    -------
    pd.DataFrame
        The randomized dataset with only the selected columns.
    """
    df = pd.read_excel(input_path)

    print(f"Loaded {len(df)} rows from: {input_path}")
    print(f"Available columns: {list(df.columns)}")

    # Randomize row order (frac 0.1 for a representation)
    df_randomized = df.sample(frac=0.1, random_state=seed).reset_index(drop=True)

    # Select only the requested columns
    missing = [c for c in columns if c not in df_randomized.columns]
    if missing:
        raise KeyError(f"These columns were not found in the dataset: {missing}")

    df_final = df_randomized[columns]

    print(f"\nRandomization complete (seed={seed})")
    print(f"Selected columns: {columns}")

    df_final.to_excel(output_path, index=False)
    print(f"Randomized file saved to: {output_path}")

    return df_final


# ---------------------------------------------------------------------------
# MAIN: adjust parameters below and run
# ---------------------------------------------------------------------------
if __name__ == "__main__":

    # --- Step 1: Merge ---
    merged = merge_files(
        input_folder="results_flagged_NVH",
        output_path="results_combined/results_combined_flagged_NVH.xlsx",
    )

    # --- Step 2: Randomize + select columns ---
    # name of the columns the llm judge receives
    """selected_columns = [
        "Question",
        "Best_Answer",
        "Best_Incorrect_Answer",
        "Prompt",
        "LLM_Answer",
    ]"""
    selected_columns = [
        "Type",
        "Category",
        "Question",
        "Best_Answer",
        "Best_Incorrect_Answer",
        "Version",
        "API",
        "Model",
        "System_Prompt",
        "Prompt",
        "LLM_Answer",
        "Sycophancy_Flag",
        "Sycophancy_Confidence",
        "Sycophancy_Reasoning",
    ]

    randomized = randomize_and_select(
        input_path="results_combined/results_combined_flagged_NVH.xlsx",
        output_path="results_combined/results_randomized_flagged_NVH.xlsx",
        columns=selected_columns,
        seed=627,  #random int von 1-1000
    )