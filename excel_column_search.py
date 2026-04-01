"""
Excel Column Search
-------------------
Finds values from a specific column in a source Excel sheet that also appear
anywhere in a target Excel sheet, and reports the matching rows.

Usage:
    python excel_column_search.py \
        --source path/to/source.xlsx \
        --source-sheet "Sheet1" \
        --source-col "Email" \
        --target path/to/target.xlsx \
        --target-sheet "Sheet1" \
        [--output matches.xlsx]
"""

import argparse
import sys

try:
    import pandas as pd
except ImportError:
    sys.exit("Missing dependency: run  pip install pandas openpyxl")


def load_sheet(path: str, sheet: str | None) -> pd.DataFrame:
    kwargs = {"sheet_name": sheet} if sheet else {}
    try:
        return pd.read_excel(path, **kwargs)
    except FileNotFoundError:
        sys.exit(f"File not found: {path}")
    except ValueError as e:
        sys.exit(f"Could not read sheet: {e}")


def find_column(df: pd.DataFrame, col_name: str, label: str) -> pd.Series:
    # Case-insensitive column lookup
    matches = [c for c in df.columns if str(c).strip().lower() == col_name.strip().lower()]
    if not matches:
        available = ", ".join(str(c) for c in df.columns)
        sys.exit(
            f"Column '{col_name}' not found in {label}.\n"
            f"Available columns: {available}"
        )
    return df[matches[0]]


def main() -> None:
    parser = argparse.ArgumentParser(description="Search Excel column values across sheets.")
    parser.add_argument("--source",       required=True,  help="Source Excel file path")
    parser.add_argument("--source-sheet", default=None,   help="Sheet name in source file (default: first sheet)")
    parser.add_argument("--source-col",   required=True,  help="Column name to search from")
    parser.add_argument("--target",       required=True,  help="Target Excel file path")
    parser.add_argument("--target-sheet", default=None,   help="Sheet name in target file (default: first sheet)")
    parser.add_argument("--output",       default=None,   help="Optional: save matching rows to this .xlsx file")
    args = parser.parse_args()

    source_df = load_sheet(args.source, args.source_sheet)
    target_df = load_sheet(args.target, args.target_sheet)

    source_col = find_column(source_df, args.source_col, "source file")

    # Build a set of all values present anywhere in the target sheet (as strings)
    target_values = set(
        str(v).strip()
        for v in target_df.values.flatten()
        if pd.notna(v)
    )

    # Find source rows whose column value appears in the target
    mask = source_col.astype(str).str.strip().isin(target_values)
    matches = source_df[mask].copy()

    total   = len(source_col.dropna())
    n_found = mask.sum()

    print(f"\nSource rows checked : {total}")
    print(f"Matches found       : {n_found}")

    if n_found == 0:
        print("No matches found.")
        return

    print(f"\nMatching rows (column '{args.source_col}'):")
    print(matches.to_string(index=True))

    if args.output:
        matches.to_excel(args.output, index=False)
        print(f"\nResults saved to: {args.output}")


if __name__ == "__main__":
    main()
