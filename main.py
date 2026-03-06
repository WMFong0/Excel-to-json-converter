#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations
import argparse
import json
from pathlib import Path
import pandas as pd

# ---- Typing (Python 3.8–3.9 compatible)
try:
    from typing import Optional, Union, Dict, Any
    SheetType = Optional[Union[str, int]]
except ImportError:
    SheetType = str | int | None  # Python 3.10+


# -------------------------------------------------
# Utility: remove empty values
# -------------------------------------------------
def clean_record(record: dict) -> dict:
    return {k: v for k, v in record.items() if pd.notna(v) and v != ""}


# -------------------------------------------------
# Convert one DataFrame into keyed JSON
# -------------------------------------------------
def dataframe_to_keyed_json(
    df: pd.DataFrame,
    always_list: bool = False,
) -> dict:
    if df.empty:
        return {}

    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    key_col = df.columns[0]
    value_cols = df.columns[1:]

    df = df.dropna(how="all")
    df = df[df[key_col].notna()]

    out = {}

    for _, row in df.iterrows():
        key = str(row[key_col]).strip()
        record = clean_record({col: row[col] for col in value_cols})

        if key in out:
            if isinstance(out[key], list):
                out[key].append(record)
            else:
                out[key] = [out[key], record]
        else:
            out[key] = record

    if always_list:
        for k, v in list(out.items()):
            if not isinstance(v, list):
                out[k] = [v]

    return out


# -------------------------------------------------
# Process workbook (one or more sheets)
# -------------------------------------------------
def process_workbook(
    input_path: Path,
    sheet: SheetType,
    always_list: bool,
    pretty: bool,
    orient_per_sheet: bool,
):
    xl = pd.ExcelFile(input_path)

    # Determine which sheets to read
    if sheet is None:
        sheets = xl.sheet_names
    elif isinstance(sheet, int):
        if sheet < 0 or sheet >= len(xl.sheet_names):
            raise ValueError(f"Sheet index {sheet} out of range.")
        sheets = [xl.sheet_names[sheet]]
    else:
        if sheet not in xl.sheet_names:
            raise ValueError(f"Sheet '{sheet}' not found. Available: {xl.sheet_names}")
        sheets = [sheet]

    # If user wants JSON grouped by sheet name
    if orient_per_sheet and len(sheets) > 1:
        result = {}
        for s in sheets:
            df = xl.parse(s)
            result[s] = dataframe_to_keyed_json(df, always_list)
        return result

    # Otherwise merge output from all selected sheets
    merged = {}
    for s in sheets:
        df = xl.parse(s)
        part = dataframe_to_keyed_json(df, always_list)

        for k, v in part.items():
            if k in merged:
                if isinstance(merged[k], list):
                    merged[k].extend(v if isinstance(v, list) else [v])
                else:
                    merged[k] = [merged[k]] + (v if isinstance(v, list) else [v])
            else:
                merged[k] = v

    return merged


# -------------------------------------------------
# CLI entry point
# -------------------------------------------------
def main():
    parser = argparse.ArgumentParser(
        description="Convert Excel to JSON keyed by the left-most column."
    )
    parser.add_argument("input", type=str, help="Path to input Excel (.xlsx/.xls)")
    parser.add_argument("-o", "--output", type=str, default=None,
                        help="Output JSON path (default: same as input)")
    parser.add_argument("-s", "--sheet", type=str, default=None,
                        help="Sheet name or index (default: all sheets)")
    parser.add_argument("--always-list", action="store_true",
                        help="Force all keys to have list values")
    parser.add_argument("--per-sheet", action="store_true",
                        help="Output JSON grouped by sheet name when multiple sheets")
    parser.add_argument("--pretty", action="store_true",
                        help="Pretty-print JSON")

    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    # Always initialize
    sheet_opt: SheetType = None

    if args.sheet is not None and args.sheet != "":
        try:
            sheet_opt = int(args.sheet)  # numeric index
        except ValueError:
            sheet_opt = args.sheet       # name

    # Convert
    result = process_workbook(
        input_path=input_path,
        sheet=sheet_opt,
        always_list=args.always_list,
        pretty=args.pretty,
        orient_per_sheet=args.per_sheet,
    )

    # Determine output path
    output_path = Path(args.output) if args.output else input_path.with_suffix(".json")

    # JSON formatting
    json_text = (
        json.dumps(result, indent=2, ensure_ascii=False)
        if args.pretty else
        json.dumps(result, separators=(",", ":"), ensure_ascii=False)
    )

    # Write JSON
    output_path.write_text(json_text, encoding="utf-8")
    print(f"✅ JSON written to: {output_path}")


# -------------------------------------------------
# Entry
# -------------------------------------------------
if __name__ == "__main__":
    main()
