# Meraki Cable Run Ingestion

Tools to ingest fiber/copper cable-run Excel workbooks and produce a grouped CSV suitable for downstream Meraki switch configuration uploads.

## Overview

Site cable-run workbooks (one tab per IDF/MDF) list patch-panel connections, trunk/fiber runs, and power cabling. These scripts read every worksheet, classify each row against standard cable color guidelines, and write a consolidated CSV with switch configuration placeholder columns.

## Requirements

### PowerShell (recommended)

- Windows PowerShell 5.1 or PowerShell 7+
- [ImportExcel](https://www.powershellgallery.com/packages/ImportExcel) module

```powershell
Install-Module ImportExcel -Scope CurrentUser
```

On Windows PowerShell 5.1, you may need NuGet first:

```powershell
Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force -Scope CurrentUser
```

### Python (optional)

```bash
pip install -r requirements.txt
```

## Quick Start

From the repository root:

```powershell
.\Ingest-CableRuns.ps1 -InputPath ".\data\M934_Fiber_Copper Cable Runs.xlsx"
```

Or with the Python script:

```bash
python ingest_cable_runs.py "data/M934_Fiber_Copper Cable Runs.xlsx"
```

## Output

By default, the CSV is written next to the input workbook:

| Attempt | Output filename |
|---------|-----------------|
| 1st | `{InputName}_output.csv` |
| 2nd | `{InputName}_output2.csv` |
| 3rd | `{InputName}_output3.csv` |

Override the path with `-OutputPath` (PowerShell) or `-o` (Python).

Rows are grouped by cable color category. Trunk and Fiber appear last; Power cabling is listed after the eight color guidelines.

### Cable Color Guidelines

| Order | Category | Color |
|-------|----------|-------|
| 1 | AP Data | White |
| 2 | Security Device/Cameras | Purple |
| 3 | AV Equipment | Grey |
| 4 | Management | Yellow |
| 5 | Data Cable | Blue |
| 6 | Don't Punch Down | Green |
| 7 | Trunk | Red |
| 8 | Fiber | Black |

Categories with no matching rows are still supported by the classification logic.

### Output Columns

| Column | Description |
|--------|-------------|
| `sheet_name` | Source worksheet tab |
| `table_type` | `standard`, `trunk_fiber`, or `power` |
| `cable_color_category` | Guideline category for the run |
| `cable_color` | Associated cable color |
| `category_sort_order` | Sort key used for grouped output |
| `source_device_model` | Origin device model |
| `source_device_name` | Origin device name |
| `source_label` | Patch panel or cable label |
| `source_port` | Origin port |
| `notes` | AP name, trunk notes, or other remarks |
| `dest_device_model` | Destination device model |
| `dest_device_name` | Destination device name |
| `dest_port` | Destination port |
| `PortType` | Switch port type (reserved for config upload) |
| `VLAN` | Access VLAN (reserved for config upload) |
| `VLAN Allowed` | Allowed VLANs (reserved for config upload) |
| `PoE` | PoE setting (reserved for config upload) |
| `RSTP` | RSTP setting (reserved for config upload) |
| `Status` | Port status (reserved for config upload) |
| `cable_length` | Cable length where available |
| `cable_type` | Cable type (e.g. Copper, MMF) |
| `excel_row` | Source row number for traceability |

The `PortType`, `VLAN`, `VLAN Allowed`, `PoE`, `RSTP`, and `Status` columns are included as placeholders for a future configuration upload workflow.

## Workbook Layout

The ingester detects three table types per worksheet:

1. **Standard cable runs** — `Device Model` / `Device Name` / `AP Name/Notes` header row
2. **Trunk and fiber** — `Device Model` / `AP Name/Notes` / `Cable Type` header row
3. **Power** — `Cable` / `Building/Room` header row (e.g. IDF power sheet)

### Classification Rules

- Category name in column A (e.g. `Don't Punch Down`) maps directly
- `M934-MV*` in notes → AP Data
- `PC and Voice` → Data Cable
- `M932-MR*` → Management
- Security/AV keywords in notes → Security / AV Equipment
- Trunk/fiber table: `MMF`/`SMF` cable type → Fiber; copper or trunk notes → Trunk

## Repository Layout

```
Meraki/
├── Ingest-CableRuns.ps1    # Primary ingestion script
├── ingest_cable_runs.py    # Python equivalent
├── requirements.txt        # Python dependencies
├── data/                   # Sample/input workbooks
└── README.md
```

## Sample Data

`data/M934_Fiber_Copper Cable Runs.xlsx` is an example workbook with MDF, IDF, trunk/fiber, and power tabs.

## Notes

- The PowerShell script opens workbooks read-only and does not save changes back to the source `.xlsx`.
- Re-run the script after updating the workbook to regenerate output CSVs.
- Generated `*_output*.csv` files are gitignored; produce them locally as needed.