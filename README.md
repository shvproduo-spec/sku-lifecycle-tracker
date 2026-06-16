# SKU LifeCycleState Change Tracker

Detects and reports changes in the `LifeCycleStateId` of SKUs between two weekly Purchase Order Proposal files.

## What it does

1. Loads two Excel snapshots from the PO Proposal archive (configurable lookback days)
2. Compares `LifeCycleStateId` for each `ItemId` between the two files
3. Outputs an Excel report listing all SKUs where the lifecycle state changed, was added, or was removed

## Requirements

- Python 3.8+
- See `requirements.txt`

```bash
pip install -r requirements.txt
```

## Configuration

Edit the constants at the top of `sku_lifecycle_changes.py`:

| Variable | Description | Default |
|---|---|---|
| `BASE_FOLDER` | Path to the archive folder containing source Excel files | *(set to your network path)* |
| `OUTPUT_FOLDER` | Path where the output Excel file will be saved | *(set to your network path)* |
| `DATE_LOOKBACK_BASE` | Days back for the "before" snapshot | `8` |
| `DATE_LOOKBACK_COMPARE` | Days back for the "after" snapshot | `1` |
| `OUTPUT_FILE_NAME` | Output filename | `SKU_LifeCycleState_Changes.xlsx` |

## Usage

```bash
python sku_lifecycle_changes.py
```

## Input file format

Source files must follow the naming convention:

```
Purchase Order Proposal DCCE YYYYMMDD.xlsx
```

Each file must contain a header row (anywhere in the sheet) with at least these columns:

- `ItemId`
- `ItemName`
- `ProductCategoryL1`
- `LifeCycleStateId`

## Output

An Excel file (`SKU_LifeCycleState_Changes.xlsx`) with a `Changes` sheet containing:

| Column | Description |
|---|---|
| `ItemId` | SKU identifier |
| `Item Name` | SKU name |
| `ProductCategoryL1` | Product category |
| `LifeCycleStateId_BEFORE` | State in the older file |
| `LifeCycleStateId_AFTER` | State in the newer file |

Rows are sorted by `ProductCategoryL1` then `ItemId`. New or removed SKUs (where one side is blank) are also included.
