from __future__ import annotations

import re
from pathlib import Path

import pandas as pd


REQUIRED_COLUMNS = [
    "Workspace",
    "Item kind",
    "Item name",
    "Operation",
    "User",
    "Duration (s)",
    "Total CU (s)",
    "% of Base capacity",
]

GROUP_KEYS = [
    "Workspace",
    "Item kind",
    "Item name",
    "Operation",
    "User",
]

SUM_COLUMNS = [
    "Duration (s)",
    "Total CU (s)",
    "% of Base capacity",
]


def normalize_column_name(name: str) -> str:
    # Normalize for matching: trim, collapse whitespace, case-insensitive.
    name = str(name)
    name = name.replace("\u00A0", " ")  # non-breaking space
    name = re.sub(r"\s+", " ", name.strip())
    return name.casefold()


def find_sheet_with_required_columns(excel_path: Path) -> tuple[str, dict[str, str]] | None:
    xls = pd.ExcelFile(excel_path)
    required_norm = [normalize_column_name(c) for c in REQUIRED_COLUMNS]

    for sheet in xls.sheet_names:
        try:
            header_only = pd.read_excel(excel_path, sheet_name=sheet, nrows=0)
        except Exception:
            continue

        col_map: dict[str, str] = {}
        for col in header_only.columns:
            col_map[normalize_column_name(col)] = str(col)

        if all(req in col_map for req in required_norm):
            return sheet, col_map

    return None


def safe_sheet_name(name: str) -> str:
    # Excel sheet names cannot contain: : \/ ? * [ ] and max length is 31
    name = re.sub(r"[:\\/?*\[\]]", " ", name)
    name = re.sub(r"\s+", " ", name).strip()
    if not name:
        name = "Sheet"
    return name[:31]


def process_workbook(excel_path: Path) -> pd.DataFrame:
    match = find_sheet_with_required_columns(excel_path)
    if match is None:
        raise ValueError(
            "No sheet found containing all required columns: " + ", ".join(REQUIRED_COLUMNS)
        )

    sheet, col_map = match
    required_norm = [normalize_column_name(c) for c in REQUIRED_COLUMNS]
    selected_original_cols = [col_map[n] for n in required_norm]

    df = pd.read_excel(excel_path, sheet_name=sheet)

    # Select and rename to the canonical column names/order.
    df = df[selected_original_cols].copy()
    df.columns = REQUIRED_COLUMNS

    # Remove redundant footer rows commonly present at the bottom of exports.
    workspace_str = (
        df["Workspace"]
        .astype("string")
        .fillna("")
        .str.replace("\u00A0", " ", regex=False)
        .str.strip()
    )

    is_total_row = workspace_str.str.casefold().eq("total")
    is_applied_filters_row = workspace_str.str.match(r"(?i)^applied\s*filters:\s*", na=False)

    # Drop rows where every required column is blank/NaN.
    all_blank = (
        df[REQUIRED_COLUMNS]
        .astype("string")
        .fillna("")
        .apply(lambda s: s.str.replace("\u00A0", " ", regex=False).str.strip())
        .eq("")
        .all(axis=1)
    )

    df = df[~(is_total_row | is_applied_filters_row | all_blank)].copy()

    # Coerce numeric columns.
    for col in SUM_COLUMNS:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    # Sort by Total CU (s) desc, take top 30.
    df = df.sort_values(by="Total CU (s)", ascending=False, kind="mergesort")
    df = df.head(30)

    # Group and sum for distinct keys.
    grouped = (
        df.groupby(GROUP_KEYS, dropna=False, as_index=False)[SUM_COLUMNS]
        .sum(numeric_only=True)
        .sort_values(by="Total CU (s)", ascending=False, kind="mergesort")
    )

    return grouped


def main() -> int:
    folder = Path(__file__).resolve().parent
    excel_files = sorted(
        [
            p
            for p in folder.glob("*.xls*")
            if p.is_file()
            and not p.name.startswith("~$")
            and p.name != "combined_results.xlsx"
        ]
    )

    if not excel_files:
        print(f"No Excel files found in {folder}")
        return 2

    out_path = folder / "combined_results.xlsx"

    frequency_parts: list[pd.DataFrame] = []

    used_sheet_names: set[str] = set()
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        for excel_path in excel_files:
            base_name = safe_sheet_name(excel_path.stem)
            sheet_name = base_name
            suffix = 2
            while sheet_name in used_sheet_names:
                # Keep within 31 chars
                sheet_name = safe_sheet_name(f"{base_name[:28]}_{suffix}")
                suffix += 1
            used_sheet_names.add(sheet_name)

            try:
                result = process_workbook(excel_path)
                result.to_excel(writer, sheet_name=sheet_name, index=False)
                frequency_parts.append(result[["Workspace", "Item name", "User"]].copy())
                print(f"OK: {excel_path.name} -> sheet '{sheet_name}' ({len(result)} rows)")
            except Exception as exc:
                error_df = pd.DataFrame({"Error": [str(exc)]})
                error_df.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f"ERROR: {excel_path.name} -> sheet '{sheet_name}': {exc}")

        if frequency_parts:
            freq_df = pd.concat(frequency_parts, ignore_index=True)
            freq_df = (
                freq_df.groupby(["Workspace", "Item name", "User"], dropna=False)
                .size()
                .reset_index(name="Frequency")
                .sort_values(by="Frequency", ascending=False, kind="mergesort")
            )

            freq_sheet = "User Frequency"
            if freq_sheet in used_sheet_names:
                suffix = 2
                while f"{freq_sheet} {suffix}" in used_sheet_names:
                    suffix += 1
                freq_sheet = f"{freq_sheet} {suffix}"
            used_sheet_names.add(freq_sheet)
            freq_df.to_excel(writer, sheet_name=safe_sheet_name(freq_sheet), index=False)

    print(f"Wrote: {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
