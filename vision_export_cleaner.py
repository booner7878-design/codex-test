#!/usr/bin/env python3
"""Clean Vision export data and generate a normalized Excel workbook.

The script accepts CSV/XLSX exports, normalizes likely field names,
computes equipment age when possible, and writes a clean Excel file.

Usage examples:
  python vision_export_cleaner.py --input vision_export.csv --output cleaned_jobs.xlsx
  python vision_export_cleaner.py --input export.xlsx --sheet Customers --watch
"""

from __future__ import annotations

import argparse
import json
import sys
import time
from dataclasses import dataclass
from datetime import datetime, date
from pathlib import Path
from typing import Dict, Iterable, Optional

pd = None


DEFAULT_COLUMN_ALIASES: Dict[str, list[str]] = {
    "customer_name": [
        "customer name",
        "name",
        "client",
        "account name",
        "customer",
    ],
    "address": [
        "address",
        "street",
        "service address",
        "customer address",
        "job address",
    ],
    "city": ["city", "town"],
    "state": ["state", "province"],
    "zip": ["zip", "zipcode", "postal code"],
    "equipment": [
        "equipment",
        "equipment name",
        "unit",
        "system",
        "model",
        "equipment type",
    ],
    "serial_number": ["serial", "serial number", "s/n"],
    "install_date": [
        "install date",
        "installed",
        "date installed",
        "in service date",
    ],
    "manufacture_date": [
        "manufacture date",
        "mfg date",
        "built date",
        "date manufactured",
    ],
    "last_service_date": [
        "last service",
        "last service date",
        "service date",
        "last maintenance",
    ],
    "notes": ["notes", "comments", "description"],
}

OUTPUT_COLUMN_ORDER = [
    "customer_name",
    "address",
    "city",
    "state",
    "zip",
    "equipment",
    "serial_number",
    "install_date",
    "manufacture_date",
    "equipment_age_years",
    "last_service_date",
    "notes",
    "source_row",
]


@dataclass
class CleanerConfig:
    aliases: Dict[str, list[str]]


def normalize_label(value: str) -> str:
    return " ".join(value.strip().lower().replace("_", " ").split())


def load_aliases(mapping_path: Optional[Path]) -> Dict[str, list[str]]:
    aliases = {k: v[:] for k, v in DEFAULT_COLUMN_ALIASES.items()}
    if mapping_path is None:
        return aliases

    loaded = json.loads(mapping_path.read_text(encoding="utf-8"))
    custom = loaded.get("aliases", loaded)

    if not isinstance(custom, dict):
        raise ValueError("Mapping file must contain an object of aliases.")

    for canonical, values in custom.items():
        if isinstance(values, str):
            values = [values]
        if not isinstance(values, list):
            raise ValueError(f"Alias values for '{canonical}' must be a list or string.")
        normalized = [normalize_label(str(v)) for v in values]
        aliases.setdefault(canonical, [])
        aliases[canonical] = list(dict.fromkeys(aliases[canonical] + normalized))
    return aliases


def detect_columns(df: pd.DataFrame, aliases: Dict[str, list[str]]) -> Dict[str, str]:
    normalized_actual = {normalize_label(c): c for c in df.columns}
    selected: Dict[str, str] = {}

    for canonical, candidates in aliases.items():
        for candidate in [canonical] + candidates:
            actual = normalized_actual.get(normalize_label(candidate))
            if actual:
                selected[canonical] = actual
                break
    return selected


def first_non_null_date(row: pd.Series, columns: Iterable[str]) -> Optional[pd.Timestamp]:
    for col in columns:
        if col not in row.index:
            continue
        value = row[col]
        if pd.isna(value) or str(value).strip() == "":
            continue
        dt = pd.to_datetime(value, errors="coerce")
        if pd.notna(dt):
            return dt
    return None


def calc_age_years(dt: Optional[pd.Timestamp], today: date) -> Optional[float]:
    if dt is None:
        return None
    days_old = (today - dt.date()).days
    if days_old < 0:
        return None
    return round(days_old / 365.2425, 2)


def build_clean_output(df: pd.DataFrame, selected: Dict[str, str]) -> pd.DataFrame:
    out = pd.DataFrame(index=df.index)

    for canonical in OUTPUT_COLUMN_ORDER:
        if canonical == "equipment_age_years" or canonical == "source_row":
            continue
        source_col = selected.get(canonical)
        out[canonical] = df[source_col] if source_col else ""

    today = datetime.utcnow().date()
    install_col = selected.get("install_date")
    mfg_col = selected.get("manufacture_date")

    ages = []
    for _, row in out.iterrows():
        dt = first_non_null_date(
            row,
            [c for c in ("install_date", "manufacture_date") if c in row.index],
        )
        if dt is None:
            original_row = df.loc[row.name]
            dt = first_non_null_date(
                original_row,
                [c for c in (install_col, mfg_col) if c],
            )
        ages.append(calc_age_years(dt, today))

    out["equipment_age_years"] = ages
    out["source_row"] = out.index + 2

    out = out[OUTPUT_COLUMN_ORDER]
    out = out.sort_values(
        by=["customer_name", "address", "equipment"],
        na_position="last",
        kind="stable",
    ).reset_index(drop=True)
    return out


def read_input(path: Path, sheet: Optional[str]) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path)
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(path, sheet_name=sheet)
    raise ValueError("Unsupported input type. Use CSV or Excel (.xlsx/.xls).")


def clean_once(input_path: Path, output_path: Path, mapping_path: Optional[Path], sheet: Optional[str]) -> None:
    aliases = load_aliases(mapping_path)
    config = CleanerConfig(aliases=aliases)

    raw = read_input(input_path, sheet=sheet)
    selected = detect_columns(raw, config.aliases)
    cleaned = build_clean_output(raw, selected)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        cleaned.to_excel(writer, index=False, sheet_name="cleaned_data")

    mapped_count = sum(1 for col in OUTPUT_COLUMN_ORDER if col in selected)
    print(
        f"Wrote {len(cleaned)} rows to {output_path} | mapped columns: {mapped_count}",
        flush=True,
    )


def watch_mode(
    input_path: Path,
    output_path: Path,
    mapping_path: Optional[Path],
    sheet: Optional[str],
    interval_seconds: int,
) -> None:
    print(f"Watching {input_path} every {interval_seconds}s (Ctrl+C to stop).")
    last_mtime: Optional[float] = None

    while True:
        try:
            current_mtime = input_path.stat().st_mtime
            mapping_mtime = mapping_path.stat().st_mtime if mapping_path and mapping_path.exists() else 0
            combined = current_mtime + mapping_mtime
            if last_mtime is None or combined > last_mtime:
                clean_once(input_path, output_path, mapping_path, sheet)
                last_mtime = combined
            time.sleep(interval_seconds)
        except KeyboardInterrupt:
            print("Stopped watch mode.")
            return


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Vision export cleaner to Excel")
    parser.add_argument("--input", required=True, type=Path, help="Input CSV/XLSX export")
    parser.add_argument("--output", required=True, type=Path, help="Output XLSX path")
    parser.add_argument("--sheet", default=None, help="Sheet name for Excel input")
    parser.add_argument("--mapping", type=Path, default=None, help="Optional JSON alias map")
    parser.add_argument("--watch", action="store_true", help="Re-run when input changes")
    parser.add_argument(
        "--interval",
        type=int,
        default=10,
        help="Polling interval in seconds for --watch mode",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    global pd
    if pd is None:
        try:
            import pandas as _pandas
        except ImportError as exc:  # pragma: no cover
            print(
                "pandas is required. Install with: pip install pandas openpyxl",
                file=sys.stderr,
            )
            return 2
        pd = _pandas

    if not args.input.exists():
        print(f"Input file not found: {args.input}", file=sys.stderr)
        return 1

    try:
        if args.watch:
            watch_mode(args.input, args.output, args.mapping, args.sheet, args.interval)
        else:
            clean_once(args.input, args.output, args.mapping, args.sheet)
        return 0
    except Exception as exc:  # pragma: no cover
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
