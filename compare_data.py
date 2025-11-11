#!/usr/bin/env python3

### this is working fine
"""
generate_id_comparison.py

Produces an Excel file that compares `id` vs `edp_uat` and `id` vs `edp_qa`.

Default behavior:
  - Reads /mnt/data/propertyproperty-DATA_MISMATCHES-20251111095019.xlsx (first sheet)
  - Processes first 500 rows
  - Writes /mnt/data/property_first500_id_comparison.xlsx

Usage:
  python generate_id_comparison.py --input /path/to/file.xlsx --rows 500 --out /path/to/out.xlsx
  Use --rows -1 to process all rows.

Requires:
  pip install pandas openpyxl
"""

import argparse
import os
import re
from difflib import SequenceMatcher
from typing import Dict, Optional, Tuple, Union

import pandas as pd

# -------------------------
# Alias / normalization map
# -------------------------
DEFAULT_ALIAS_MAP: Dict[str, str] = {
    "ltd": "limited",
    "limited": "limited",
    "co": "company",
    "co.": "company",
    "co,ltd": "company limited",
    "co.ltd": "company limited",
    "co.ltd.": "company limited",
    "corp": "corporation",
    "inc": "incorporated",
    "svc": "service",
    "services": "service",
    "pvt": "private",
    "pt": "part",
    "&": "and",
    "and": "and",
    "st": "street",
    "street": "street",
    "rd": "road",
    "road": "road",
    "llp": "limited liability partnership",
    "plc": "public limited company",
    "(leased)": "leased",
    "leased": "leased",
    "int'l": "international",
    "intl": "international",
    "int": "international"
}

# -------------------------
# Normalization & comparison
# -------------------------
def normalize_text(value: object, alias_map: Dict[str, str]) -> str:
    """Normalize: lowercase, strip surrounding brackets, remove punctuation, map aliases, collapse spaces."""
    if pd.isna(value):
        return ""
    s = str(value).strip().lower()
    # remove outer parentheses/brackets
    s = re.sub(r'^[\(\[\{]+', '', s)
    s = re.sub(r'[\)\]\}]+$', '', s)
    # remove quotes and unusual punctuation; replace separators with single space
    s = re.sub(r"[\"'`~@#\$%\^=<>?\|\*]+", "", s)
    s = re.sub(r"[\.,;:/\\\-\_]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    tokens = [t for t in s.split(" ") if t]
    mapped = []
    for t in tokens:
        key = t.strip(".").strip()
        mapped.append(alias_map.get(key, key))
    return " ".join(mapped)

def similarity(a: str, b: str) -> float:
    return SequenceMatcher(None, a, b).ratio()

def compare_values(a_raw: object, b_raw: object, alias_map: Dict[str, str],
                   fuzzy_threshold: float = 0.90, order_insensitive: bool = True) -> Tuple[bool, float, str, str]:
    """
    Compare two raw values after normalization.
    Returns: (is_match, similarity_score, normalized_a, normalized_b)
    """
    na = normalize_text(a_raw, alias_map)
    nb = normalize_text(b_raw, alias_map)

    # exact normalized equality
    if na == nb:
        return True, 1.0, na, nb

    # order-insensitive token equality (useful for names)
    if order_insensitive:
        if sorted(na.split()) == sorted(nb.split()):
            return True, 1.0, na, nb

    # fuzzy fallback
    score = similarity(na, nb)
    return (score >= fuzzy_threshold), score, na, nb

# -------------------------
# Main processing function
# -------------------------
def generate_comparison(
    input_path_or_df: Union[str, pd.DataFrame],
    id_col: str = "id",
    uat_col: str = "edp_uat",
    qa_col: str = "edp_qa",
    alias_map: Optional[Dict[str, str]] = None,
    fuzzy_threshold: float = 0.90,
    order_insensitive: bool = True,
    rows: int = 500,
    out_path: Optional[str] = None,
    overwrite: bool = False
) -> Tuple[pd.DataFrame, dict]:
    """
    Add comparison columns for id vs edp_uat and id vs edp_qa and write output Excel.
    If rows == -1, process all rows; otherwise process min(rows, total_rows).
    """
    if alias_map is None:
        alias_map = dict(DEFAULT_ALIAS_MAP)

    # Load dataframe
    if isinstance(input_path_or_df, pd.DataFrame):
        df = input_path_or_df.copy()
    else:
        if not os.path.exists(input_path_or_df):
            raise FileNotFoundError(f"Input not found: {input_path_or_df}")
        if str(input_path_or_df).lower().endswith((".xls", ".xlsx")):
            df = pd.read_excel(input_path_or_df, sheet_name=0)
        else:
            df = pd.read_csv(input_path_or_df)

    # If required columns missing and file has at least 3 columns, rename first three to id, edp_uat, edp_qa
    if not ({id_col, uat_col, qa_col} <= set(df.columns)):
        if df.shape[1] >= 3:
            cols = list(df.columns)
            cols[0], cols[1], cols[2] = id_col, uat_col, qa_col
            df.columns = cols
        else:
            missing = {id_col, uat_col, qa_col} - set(df.columns)
            raise ValueError(f"Missing required columns: {missing}")

    total = len(df)
    process_n = total if rows == -1 else min(rows, total)

    # Prepare containers
    normalized_id_list = []
    normalized_uat_list = []
    normalized_qa_list = []
    sim_id_uat = []
    sim_id_qa = []
    matched_id_vs_uat = []
    matched_id_vs_qa = []

    for i in range(process_n):
        row = df.iloc[i]
        id_val = row[id_col]
        uat_val = row[uat_col]
        qa_val = row[qa_col]

        match_uat, score_uat, n_id, n_uat = compare_values(id_val, uat_val, alias_map, fuzzy_threshold, order_insensitive)
        match_qa, score_qa, n_id2, n_qa = compare_values(id_val, qa_val, alias_map, fuzzy_threshold, order_insensitive)

        normalized_id_list.append(n_id)
        normalized_uat_list.append(n_uat)
        normalized_qa_list.append(n_qa)
        sim_id_uat.append(round(score_uat, 4) if isinstance(score_uat, float) else score_uat)
        sim_id_qa.append(round(score_qa, 4) if isinstance(score_qa, float) else score_qa)
        matched_id_vs_uat.append(bool(match_uat))
        matched_id_vs_qa.append(bool(match_qa))

    # Build output DataFrame (copy original)
    out_df = df.copy()
    out_df.loc[:process_n-1, "normalized_id"] = normalized_id_list
    out_df.loc[:process_n-1, "normalized_uat"] = normalized_uat_list
    out_df.loc[:process_n-1, "normalized_qa"] = normalized_qa_list
    out_df.loc[:process_n-1, "similarity_id_vs_uat"] = sim_id_uat
    out_df.loc[:process_n-1, "similarity_id_vs_qa"] = sim_id_qa
    out_df.loc[:process_n-1, "matched_id_vs_uat"] = matched_id_vs_uat
    out_df.loc[:process_n-1, "matched_id_vs_qa"] = matched_id_vs_qa
    out_df.loc[:process_n-1, "matched_both"] = [a and b for a, b in zip(matched_id_vs_uat, matched_id_vs_qa)]

    # For rows not processed, set NaN to new columns
    if process_n < total:
        for col in ["normalized_id", "normalized_uat", "normalized_qa",
                    "similarity_id_vs_uat", "similarity_id_vs_qa",
                    "matched_id_vs_uat", "matched_id_vs_qa", "matched_both"]:
            out_df.loc[process_n:, col] = pd.NA

    # Determine output path
    if out_path:
        final_out = out_path
    else:
        if isinstance(input_path_or_df, pd.DataFrame):
            final_out = "output_with_id_matches.xlsx"
        else:
            base, ext = os.path.splitext(os.path.basename(str(input_path_or_df)))
            final_out = os.path.join(os.path.dirname(str(input_path_or_df)), f"{base}_with_id_matches{ext if ext else '.xlsx'}")

    if overwrite and os.path.exists(final_out):
        try:
            os.remove(final_out)
        except Exception:
            pass

    # Ensure xlsx extension for output
    if not final_out.lower().endswith(".xlsx"):
        final_out = final_out + ".xlsx"

    out_df.to_excel(final_out, index=False)

    summary = {
        "total_rows": total,
        "processed_rows": process_n,
        "matches_id_vs_uat": int(sum(1 for v in matched_id_vs_uat if v)),
        "matches_id_vs_qa": int(sum(1 for v in matched_id_vs_qa if v)),
        "matches_both": int(sum(1 for v in (a and b for a, b in zip(matched_id_vs_uat, matched_id_vs_qa)) if v)),
        "saved_to": final_out
    }

    return out_df, summary

# -------------------------
# CLI wrapper
# -------------------------
def main():
    parser = argparse.ArgumentParser(description="Compare id vs edp_uat and id vs edp_qa, add matched flags.")
    parser.add_argument("--input", "-i", required=False,
                        default="/home/vitwit/Downloads/propertyproperty-DATA_MISMATCHES-20251111095019.xlsx",
                        help="Input CSV/XLSX path")
    parser.add_argument("--rows", "-r", type=int, default=-1, help="Rows to process (default 500). Use -1 for all")
    parser.add_argument("--out", "-o", default=None, help="Output path (optional)")
    parser.add_argument("--threshold", "-t", type=float, default=0.90, help="Fuzzy similarity threshold (0..1)")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite output if exists")
    args = parser.parse_args()

    out_df, summary = generate_comparison(
        args.input,
        id_col="id",
        uat_col="edp_uat",
        qa_col="edp_qa",
        alias_map=DEFAULT_ALIAS_MAP,
        fuzzy_threshold=args.threshold,
        order_insensitive=True,
        rows=args.rows,
        out_path=args.out,
        overwrite=args.overwrite
    )

    print("Done. Summary:")
    for k, v in summary.items():
        print(f"  {k}: {v}")

if __name__ == "__main__":
    main()
