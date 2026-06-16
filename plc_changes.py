import pandas as pd
import os
from datetime import datetime, timedelta


BASE_FOLDER = r"B:\16.Sally Europe\03.Supply_Chain\5. SUPPLY PLANNING\4. PO PROPOSAL ALL COUNTRIES\0. ARCHIVE"

OUTPUT_FOLDER = r"B:\16.Sally Europe\03.Supply_Chain\5. SUPPLY PLANNING\4. PO PROPOSAL ALL COUNTRIES\PLC Changes"

REQUIRED_COLS = [
    "ItemId",
    "ItemName",
    "ProductCategoryL1",
    "LifeCycleStateId"
]

print("RUNNING FILE:", __file__)

def load_file(path):

    print(f"Loading: {path}")

    df = pd.read_excel(path, engine="openpyxl", header=None)

    # find header row dynamically
    for i in range(len(df)):

        row = df.iloc[i].astype(str).str.strip().tolist()

        if all(col in row for col in REQUIRED_COLS):

            header_row = i
            break
    else:
        raise Exception("Header row not found")

    df = pd.read_excel(path, engine="openpyxl", header=header_row)

    df.columns = [str(c).strip() for c in df.columns]

    return df[REQUIRED_COLS]


def build_filename(date_str):

    return os.path.join(
        BASE_FOLDER,
        f"Purchase Order Proposal DCCE {date_str}.xlsx"
    )


def compare(file_before, file_after, output_file):

    before = load_file(file_before)
    after = load_file(file_after)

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

    merged = pd.merge(
        before,
        after,
        on="ItemId",
        how="outer"
    )

    merged["Item Name"] = merged["ItemName_AFTER"].combine_first(
        merged["ItemName_BEFORE"]
    )

    merged["ProductCategoryL1"] = merged["ProductCategoryL1_AFTER"].combine_first(
        merged["ProductCategoryL1_BEFORE"]
    )

    result = merged[
        [
            "ItemId",
            "Item Name",
            "ProductCategoryL1",
            "LifeCycleStateId_BEFORE",
            "LifeCycleStateId_AFTER"
        ]
    ]

    result = result[
        (
            result["LifeCycleStateId_BEFORE"]
            != result["LifeCycleStateId_AFTER"]
        )
        |
        (result["LifeCycleStateId_BEFORE"].isna())
        |
        (result["LifeCycleStateId_AFTER"].isna())
    ]

    result = result.sort_values(
        by=["ProductCategoryL1", "ItemId"]
    )

    date_before = os.path.basename(file_before) \
        .split()[-1] \
        .replace(".xlsx", "")

    date_after = os.path.basename(file_after) \
        .split()[-1] \
        .replace(".xlsx", "")

    os.makedirs(OUTPUT_FOLDER, exist_ok=True)

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

        result.to_excel(
            writer,
            index=False,
            sheet_name="Changes"
        )

        sheet = writer.sheets["Changes"]

        sheet.insert_rows(1)

        sheet["A1"] = (
            f"SKU LifeCycleState Changes "
            f"- {date_before} vs {date_after}"
        )

    print(f"\nFile saved:\n{output_file}")


if __name__ == "__main__":

    today = datetime.today()

    before_date = (
        today - timedelta(days=8)
    ).strftime("%Y%m%d")

    after_date = (
        today - timedelta(days=1)
    ).strftime("%Y%m%d")

    file_before = build_filename(before_date)
    file_after = build_filename(after_date)

    output_file = os.path.join(
        OUTPUT_FOLDER,
        "SKU_LifeCycleState_Changes.xlsx"
    )

    compare(
        file_before,
        file_after,
        output_file
    )

print("SCRIPT STARTED")
print(f" {output_file}has been saved.")