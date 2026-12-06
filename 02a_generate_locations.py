
from pathlib import Path

import pandas as pd
import numpy as np
from openpyxl import load_workbook

import shutil
from datetime import datetime

from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.styles import Alignment


# Project configuration
PROJECT_DIR = Path(__file__).resolve().parent

WORKBOOK_PATH = (
    PROJECT_DIR /
    "Competitive_Customer_Engagement_Model_v1.xlsx"
)

LOCATIONS_SHEET = "04_Locations"

ZONES_TABLE = "tblZones"
WEIGHTS_TABLE = "tblLocationWeights"
LOCATIONS_TABLE = "tblLocations"

if not WORKBOOK_PATH.is_file():
    raise FileNotFoundError(
        f"Workbook not found: {WORKBOOK_PATH}"
    )

print("Workbook located successfully.")


# Reusable Excel table reader
def read_excel_table(workbook, sheet_name, table_name):

    worksheet = workbook[sheet_name]
    table = worksheet.tables[table_name]

    rows = [
        [cell.value for cell in row]
        for row in worksheet[table.ref]
    ]

    return pd.DataFrame(
        rows[1:],
        columns=rows[0]
    )


# Retrieve geographical reference data
workbook = load_workbook(
    WORKBOOK_PATH,
    data_only=True
)

try:
    zones = read_excel_table(
        workbook,
        LOCATIONS_SHEET,
        ZONES_TABLE
    )

    weights = read_excel_table(
        workbook,
        LOCATIONS_SHEET,
        WEIGHTS_TABLE
    )

finally:
    workbook.close()

print("\nReference tables retrieved.")
print(f"Geographical zones: {len(zones)}")
print(f"Location weight records: {len(weights)}")


# Validate reference data
print("\nValidating reference tables...")

location_types = [
    "RES",
    "COM",
    "RET",
    "TRN",
    "AIR",
    "MED",
    "EDU",
    "IND",
    "HTL",
    "REC",
    "FNB"
]

required_zone_columns = [
    "Zone_Code",
    "Region",
    "Zone",
    "Latitude",
    "Longitude"
]

required_weight_columns = [
    "Zone_Code"
] + location_types

if list(zones.columns) != required_zone_columns:
    raise ValueError(
        "Unexpected geographical table columns."
    )

if list(weights.columns) != required_weight_columns:
    raise ValueError(
        "Unexpected location weight columns."
    )

if zones.empty or weights.empty:
    raise ValueError("Reference tables are empty.")

if zones.isna().any().any():
    raise ValueError("Missing geographical values.")

if weights.isna().any().any():
    raise ValueError("Missing location weights.")

if not zones["Zone_Code"].is_unique:
    raise ValueError("Duplicate geographical zone codes.")

if not weights["Zone_Code"].is_unique:
    raise ValueError("Duplicate weight table zone codes.")

if set(zones["Zone_Code"]) != set(weights["Zone_Code"]):
    raise ValueError(
        "Zone codes do not match between tables."
    )

if not zones["Latitude"].between(-90, 90).all():
    raise ValueError("Invalid latitude values.")

if not zones["Longitude"].between(-180, 180).all():
    raise ValueError("Invalid longitude values.")

weight_values = weights[location_types].apply(
    pd.to_numeric,
    errors="raise"
)

if not np.isfinite(weight_values.to_numpy()).all():
    raise ValueError("Non-finite location weights.")

if not (
    (weight_values >= 0) &
    (weight_values <= 5)
).all().all():
    raise ValueError(
        "Location weights must be between 0 and 5."
    )

if not (weight_values % 1 == 0).all().all():
    raise ValueError("Location weights must be integers.")

if (weight_values.sum(axis=1) == 0).any():
    raise ValueError(
        "A geographical zone has no eligible locations."
    )

if (weight_values.sum(axis=0) == 0).any():
    raise ValueError(
        "A location type has no eligible zones."
    )

weights[location_types] = weight_values.astype(int)

print("Reference table validation: PASS")


# Transform wide-format weights into long format
print("\nTransforming location weights...")

location_weights = weights.melt(
    id_vars=["Zone_Code"],
    value_vars=location_types,
    var_name="Location_Type",
    value_name="Selection_Weight"
)

print(
    f"Potential zone-type combinations: "
    f"{len(location_weights)}"
)

# Exclude zero-weight locations
location_weights = location_weights[
    location_weights["Selection_Weight"] > 0
].copy()

print(
    f"Eligible zone-type combinations: "
    f"{len(location_weights)}"
)


# Join geographical information
locations = location_weights.merge(
    zones,
    on="Zone_Code",
    how="left",
    validate="many_to_one"
)

if locations.isna().any().any():
    raise ValueError(
        "Missing values after geographical merge."
    )

print("\nGeographical merge: PASS")


# Generate unique location identifiers
locations["Location_ID"] = (
    locations["Zone_Code"]
    + "_"
    + locations["Location_Type"]
    + "_001"
)

# Select and arrange output columns
locations = locations[
    [
        "Location_ID",
        "Region",
        "Zone",
        "Location_Type",
        "Latitude",
        "Longitude",
        "Selection_Weight"
    ]
]

# Sort the generated dataset
locations = locations.sort_values(
    by=["Region", "Zone", "Location_Type"]
).reset_index(drop=True)

print("\nLocation identifiers generated.")


# Validate generated location master
print("\nValidating generated locations...")

expected_location_count = int(
    (weight_values > 0).sum().sum()
)

if len(locations) != expected_location_count:
    raise ValueError("Location count mismatch.")

if not locations["Location_ID"].is_unique:
    raise ValueError("Duplicate location identifiers.")

if locations.isna().any().any():
    raise ValueError("Missing generated location values.")

if not locations["Location_Type"].isin(
    location_types
).all():
    raise ValueError("Invalid location types.")

if not locations["Selection_Weight"].between(
    1, 5
).all():
    raise ValueError("Invalid generated selection weights.")

if locations["Zone"].nunique() != len(zones):
    raise ValueError("Missing geographical zones.")

print("Generated location validation: PASS")

# Display summary
print("\nLocation master preview:")
print(locations.head(10).to_string(index=False))

print("\nLocations by region:")
print(locations["Region"].value_counts())

print("\nLocations by type:")
print(locations["Location_Type"].value_counts())

print(f"\nTotal geographical zones: {len(zones)}")
print(f"Total location types: {len(location_types)}")
print(f"Total generated locations: {len(locations)}")

print("\nLocation generation completed successfully.")


# Prepare Excel export
print("\nPreparing Excel export...")

BACKUP_DIR = PROJECT_DIR / "Backups"

BACKUP_DIR.mkdir(
    parents=True,
    exist_ok=True
)

timestamp = datetime.now().strftime(
    "%Y%m%d_%H%M%S_%f"
)

backup_path = BACKUP_DIR / (
    f"{WORKBOOK_PATH.stem}_{timestamp}.xlsx"
)

temporary_path = PROJECT_DIR / (
    f"{WORKBOOK_PATH.stem}_{timestamp}_temp.xlsx"
)

shutil.copy2(
    WORKBOOK_PATH,
    backup_path
)

print(f"Backup created: {backup_path}")



# Open workbook for export
workbook = load_workbook(WORKBOOK_PATH)

worksheet = workbook[LOCATIONS_SHEET]

# Record reference table ranges
zones_reference = worksheet.tables[ZONES_TABLE].ref
weights_reference = worksheet.tables[WEIGHTS_TABLE].ref

# Remove existing generated location table only
if LOCATIONS_TABLE in worksheet.tables:

    existing_table = worksheet.tables[LOCATIONS_TABLE]

    min_col, min_row, max_col, max_row = (
        range_boundaries(existing_table.ref)
    )

    if min_col != 1 or min_row != 1 or max_col != 7:
        raise ValueError(
            "Existing location table is outside "
            "the designated output area."
        )

    del worksheet.tables[LOCATIONS_TABLE]

    for row in worksheet.iter_rows(
        min_row=min_row,
        max_row=max_row,
        min_col=min_col,
        max_col=max_col
    ):
        for cell in row:
            cell.value = None

    print("Previous location output cleared.")


# Check output area before writing
for row in worksheet.iter_rows(
    min_row=2,
    max_row=len(locations) + 1,
    min_col=1,
    max_col=7
):
    for cell in row:
        if cell.value is not None:
            raise ValueError(
                f"Unexpected existing data: {cell.coordinate}"
            )

# Write column headers
for column_number, header in enumerate(
    locations.columns,
    start=1
):
    worksheet.cell(
        row=1,
        column=column_number,
        value=header
    )

# Write location records
for row_number, record in enumerate(
    locations.itertuples(
        index=False,
        name=None
    ),
    start=2
):
    for column_number, value in enumerate(
        record,
        start=1
    ):
        worksheet.cell(
            row=row_number,
            column=column_number,
            value=value
        )

print(f"Location records written: {len(locations)}")


# Create generated location table
last_row = len(locations) + 1

table_reference = f"A1:G{last_row}"

location_table = Table(
    displayName=LOCATIONS_TABLE,
    ref=table_reference
)

location_table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False
)

worksheet.add_table(location_table)

print(f"Location table created: {table_reference}")

# Format generated location columns only
for column_number, column_name in enumerate(
    locations.columns,
    start=1
):
    maximum_length = max(
        len(str(column_name)),
        locations[column_name].astype(str).str.len().max()
    )

    worksheet.column_dimensions[
        get_column_letter(column_number)
    ].width = max(18, maximum_length + 3)

    worksheet.cell(
        row=1,
        column=column_number
    ).alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

# Format geographical coordinates
for row_number in range(2, last_row + 1):

    worksheet.cell(
        row=row_number,
        column=5
    ).number_format = "0.0000"

    worksheet.cell(
        row=row_number,
        column=6
    ).number_format = "0.0000"

print("Location table formatting completed.")


# Save temporary workbook
workbook.save(temporary_path)
workbook.close()

print(f"Temporary workbook saved: {temporary_path}")


# Verify temporary workbook
print("\nVerifying exported workbook...")

verification_workbook = load_workbook(
    temporary_path,
    data_only=True
)

try:
    verification_sheet = verification_workbook[
        LOCATIONS_SHEET
    ]

    # Verify generated table range
    if verification_sheet.tables[
        LOCATIONS_TABLE
    ].ref != table_reference:
        raise ValueError(
            "Exported location table range mismatch."
        )

    # Retrieve exported tables
    exported_locations = read_excel_table(
        verification_workbook,
        LOCATIONS_SHEET,
        LOCATIONS_TABLE
    )

    exported_zones = read_excel_table(
        verification_workbook,
        LOCATIONS_SHEET,
        ZONES_TABLE
    )

    exported_weights = read_excel_table(
        verification_workbook,
        LOCATIONS_SHEET,
        WEIGHTS_TABLE
    )

    # Verify generated location records
    pd.testing.assert_frame_equal(
        locations.reset_index(drop=True),
        exported_locations.reset_index(drop=True),
        check_dtype=False
    )

    print("Full location dataset comparison: PASS")

    # Verify geographical reference table
    pd.testing.assert_frame_equal(
        zones.reset_index(drop=True),
        exported_zones.reset_index(drop=True),
        check_dtype=False
    )

    print("Geographical reference preservation: PASS")

    # Verify location weights
    pd.testing.assert_frame_equal(
        weights.reset_index(drop=True),
        exported_weights.reset_index(drop=True),
        check_dtype=False
    )

    print("Location weight preservation: PASS")

    # Verify reference table positions
    if verification_sheet.tables[
        ZONES_TABLE
    ].ref != zones_reference:
        raise ValueError("Geographical table range changed.")

    if verification_sheet.tables[
        WEIGHTS_TABLE
    ].ref != weights_reference:
        raise ValueError("Weight table range changed.")

    print("Reference table range preservation: PASS")

finally:
    verification_workbook.close()

# Replace original workbook after verification
temporary_path.replace(WORKBOOK_PATH)

print("\nExcel export completed successfully.")
print(f"Workbook: {WORKBOOK_PATH}")
print(f"Backup: {backup_path}")
print(f"Location records exported: {len(locations)}")
print(f"Excel table: {LOCATIONS_TABLE}")
print(f"Table range: {table_reference}")
