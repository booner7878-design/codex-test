# Vision Export → Clean Excel

This repository now includes a small MVP script that takes exported data from Vision (CSV or Excel), normalizes it, and writes a clean Excel workbook you can keep updating.

## What it does

`vision_export_cleaner.py`:
- Loads a Vision export (`.csv`, `.xlsx`, `.xls`).
- Detects common columns (customer name, address, equipment, install/manufacture dates, etc.).
- Calculates `equipment_age_years` from install date (or manufacture date as fallback).
- Writes a clean `.xlsx` output with consistent columns.
- Optional watch mode: automatically re-runs cleanup whenever the source export changes.

## Output columns

The cleaned output sheet (`cleaned_data`) is standardized to:

1. `customer_name`
2. `address`
3. `city`
4. `state`
5. `zip`
6. `equipment`
7. `serial_number`
8. `install_date`
9. `manufacture_date`
10. `equipment_age_years`
11. `last_service_date`
12. `notes`
13. `source_row` (row number from original export)

## Setup

```bash
python -m pip install pandas openpyxl
```

## Basic usage

```bash
python vision_export_cleaner.py \
  --input /path/to/vision_export.csv \
  --output /path/to/cleaned_equipment.xlsx
```

For Excel input with a specific sheet:

```bash
python vision_export_cleaner.py \
  --input /path/to/vision_export.xlsx \
  --sheet "Export" \
  --output /path/to/cleaned_equipment.xlsx
```

## Auto-refresh when updated

If Vision export gets replaced/updated regularly, run watch mode:

```bash
python vision_export_cleaner.py \
  --input /path/to/vision_export.csv \
  --output /path/to/cleaned_equipment.xlsx \
  --watch --interval 15
```

This checks every 15 seconds and regenerates the cleaned file if source (or mapping file) changes.

## Optional custom mapping file

If your export uses uncommon column names, create a JSON file:

```json
{
  "aliases": {
    "customer_name": ["Customer Full Name", "Cust Name"],
    "equipment": ["Unit Description", "System Type"],
    "install_date": ["Date Installed"]
  }
}
```

Then run:

```bash
python vision_export_cleaner.py \
  --input /path/to/vision_export.csv \
  --output /path/to/cleaned_equipment.xlsx \
  --mapping /path/to/mapping.json
```
