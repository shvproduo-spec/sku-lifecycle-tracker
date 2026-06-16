import pandas as pd
import os
import sys
import logging
from datetime import datetime, timedelta

# ---------------- CONFIG ----------------
BASE_FOLDER = r"PATH\TO\YOUR\ARCHIVE"
OUTPUT_FOLDER = r"PATH\TO\YOUR\ARCHIVE"

REQUIRED_COLS = [
    "ItemId",
    "ItemName",
    "ProductCategoryL1",
    "LifeCycleStateId"
]

DATE_LOOKBACK_BASE = 8
DATE_LOOKBACK_COMPARE = 1
OUTPUT_FILE_NAME = "SKU_LifeCycleState_Changes.xlsx"

# ---------------- LOGGING ----------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)

# ---------------- CORE FUNCTIONS ----------------
def build_filename(date_str: str) -> str:
    return os.path.join(
        BASE_FOLDER,
        f"Purchase Order Proposal DCCE {date_str}.xlsx"
    )

def validate_file(path: str):
    if not os.path.exists(path):
        logging.error(f"Missing file: {path}")
        sys.exit(1)

def load_file(path: str) -> pd.DataFrame:
    logging.info(f"Loading file: {path}")
    raw = pd.read_excel(path, engine="openpyxl", header=None)

    header_row = None
    for i in range(len(raw)):
        row = raw.iloc[i].astype(str).str.strip().tolist()
        if all(col in row for col in REQUIRED_COLS):
            header_row = i
            break

    if header_row is None:
        logging.error("Header row not found")
        sys.exit(1)

    df = pd.read_excel(path, engine="openpyxl", header=header_row)
    df.columns = df.columns.astype(str).str.strip()

    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        logging.error(f"Missing required columns: {missing}")
        sys.exit(1)

    return df[REQUIRED_COLS]

def transform(before: pd.DataFrame, after: pd.DataFrame) -> pd.DataFrame:
    before = before.rename(columns={
        "ItemName": "ItemName_BEFORE",
        "ProductCategoryL1": "ProductCategoryL1_BEFORE",
        "LifeCycleStateId": "LifeCycleStateId_BEFORE"
    })
    after = after.rename(columns={
        "ItemName": "ItemName_AFTER",
        "ProductCategoryL1": "ProductCategoryL1_AFTER",
        "LifeCycleStateId": "LifeCycleStateId_AFTER"
    })

    merged = pd.merge(before, after, on="ItemId", how="outer")
    merged["Item Name"] = merged["ItemName_AFTER"].combine_first(merged["ItemName_BEFORE"])
    merged["ProductCategoryL1"] = merged["ProductCategoryL1_AFTER"].combine_first(
        merged["ProductCategoryL1_BEFORE"]
    )

    result = merged[[
        "ItemId",
        "Item Name",
        "ProductCategoryL1",
        "LifeCycleStateId_BEFORE",
        "LifeCycleStateId_AFTER"
    ]]

    result = result[
        (result["LifeCycleStateId_BEFORE"] != result["LifeCycleStateId_AFTER"])
        | result["LifeCycleStateId_BEFORE"].isna()
        | result["LifeCycleStateId_AFTER"].isna()
    ]

    return result.sort_values(["ProductCategoryL1", "ItemId"])

def export(result: pd.DataFrame, output_file: str, file_before: str, file_after: str):
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    date_before = os.path.basename(file_before).split()[-1].replace(".xlsx", "")
    date_after = os.path.basename(file_after).split()[-1].replace(".xlsx", "")

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        result.to_excel(writer, index=False, sheet_name="Changes")
        sheet = writer.sheets["Changes"]
        sheet.insert_rows(1)
        sheet["A1"] = f"SKU LifeCycleState Changes - {date_before} vs {date_after}"

    logging.info(f"Saved output: {output_file}")

# ---------------- MAIN PIPELINE ----------------
def main():
    today = datetime.today()
    file_before = build_filename((today - timedelta(days=DATE_LOOKBACK_BASE)).strftime("%Y%m%d"))
    file_after = build_filename((today - timedelta(days=DATE_LOOKBACK_COMPARE)).strftime("%Y%m%d"))
    output_file = os.path.join(OUTPUT_FOLDER, OUTPUT_FILE_NAME)

    validate_file(file_before)
    validate_file(file_after)

    logging.info("Files validated. Starting pipeline...")

    before = load_file(file_before)
    after = load_file(file_after)

    result = transform(before, after)
    export(result, output_file, file_before, file_after)

    logging.info("PIPELINE COMPLETED SUCCESSFULLY")
    sys.exit(0)

if __name__ == "__main__":
    main()
