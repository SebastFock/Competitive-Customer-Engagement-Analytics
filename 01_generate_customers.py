
from pathlib import Path

import pandas as pd
import numpy as np
from openpyxl import load_workbook

import shutil
from datetime import datetime

from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment


# Project configuration
PROJECT_DIR = Path(__file__).resolve().parent

WORKBOOK_PATH = (
    PROJECT_DIR /
    "Competitive_Customer_Engagement_Model_v1.xlsx"
)

ASSUMPTIONS_SHEET = "01_Assumptions"
CUSTOMERS_SHEET = "02_Customers"
ASSUMPTIONS_TABLE = "tblAssumptions"

# Verify that the workbook exists
if not WORKBOOK_PATH.is_file():
    raise FileNotFoundError(
        f"Workbook not found: {WORKBOOK_PATH}"
    )

print("Workbook located successfully.")
print(WORKBOOK_PATH)


# Read the Excel assumptions table
workbook = load_workbook(WORKBOOK_PATH)
worksheet = workbook[ASSUMPTIONS_SHEET]

table = worksheet.tables[ASSUMPTIONS_TABLE]
table_range = table.ref

rows = [
    [cell.value for cell in row]
    for row in worksheet[table_range]
]

workbook.close()

# Convert the Excel table into a DataFrame
assumptions_df = pd.DataFrame(
    rows[1:],
    columns=rows[0]
)

# Convert parameters into a dictionary
assumptions = dict(
    zip(
        assumptions_df["Parameter"],
        assumptions_df["Value"]
    )
)

print("\nModel assumptions:")

for parameter, value in assumptions.items():
    print(f"{parameter}: {value}")


# Validate model assumptions
print("\nValidating assumptions...")

# Check for duplicate parameter names
if assumptions_df["Parameter"].duplicated().any():
    raise ValueError("Duplicate parameter names detected.")

# Validate integer parameters
integer_parameters = [
    "Customer_Count",
    "Observation_Days",
    "Random_Seed",
    "Baseline_Days",
    "Promotion_Days",
    "Post_Promotion_Days"
]

for parameter in integer_parameters:
    value = float(assumptions[parameter])

    if not value.is_integer() or value < 0:
        raise ValueError(
            f"{parameter} must be a non-negative integer."
        )

    assumptions[parameter] = int(value)

customer_count = assumptions["Customer_Count"]
random_seed = assumptions["Random_Seed"]

if customer_count <= 0:
    raise ValueError("Customer count must be positive.")

if assumptions["Monthly_Ride_Frequency"] <= 0:
    raise ValueError("Ride frequency must be positive.")

# Define customer segments
segments = [
    "Multi_Platform",
    "Grab_Only",
    "Lapsed_Grab_Rider",
    "Non_Rider_Grab_User"
]

segment_probabilities = [
    float(assumptions[segment])
    for segment in segments
]

journey_probabilities = [
    float(assumptions["Urgent"]),
    float(assumptions["Routine"]),
    float(assumptions["Flexible"])
]

# Validate probability distributions
for name, probabilities in [
    ("Customer segments", segment_probabilities),
    ("Journey types", journey_probabilities)
]:
    if not all(0 <= p <= 1 for p in probabilities):
        raise ValueError(
            f"{name}: probabilities must be between 0 and 1."
        )

    if not np.isclose(sum(probabilities), 1):
        raise ValueError(
            f"{name}: probabilities must sum to 1."
        )

# Validate experiment duration
total_days = (
    assumptions["Baseline_Days"]
    + assumptions["Promotion_Days"]
    + assumptions["Post_Promotion_Days"]
)

if total_days != assumptions["Observation_Days"]:
    raise ValueError("Experiment duration does not match.")


# Validate behavioural distribution parameters
shape_parameters = [
    "Sensitivity_Alpha",
    "Sensitivity_Beta"
]

for segment in segments:
    shape_parameters.extend([
        f"{segment}_Brand_Alpha",
        f"{segment}_Brand_Beta"
    ])

for parameter in shape_parameters:
    value = float(assumptions[parameter])

    if not np.isfinite(value) or value <= 0:
        raise ValueError(
            f"{parameter} must be finite and positive."
        )

# Validate additional probabilities
for parameter in [
    "Informal_Ride_Max_Probability",
    "Membership_Probability"
]:
    if not 0 <= assumptions[parameter] <= 1:
        raise ValueError(
            f"{parameter} must be between 0 and 1."
        )

exponent = assumptions["Informal_Ride_Risk_Exponent"]

if not np.isfinite(exponent) or exponent <= 0:
    raise ValueError("Risk exponent must be positive.")

# Validate tenure boundaries
for parameter in [
    "Minimum_Tenure_Months",
    "Maximum_Tenure_Months"
]:
    value = float(assumptions[parameter])

    if not value.is_integer() or value < 1:
        raise ValueError(
            f"{parameter} must be a positive integer."
        )

    assumptions[parameter] = int(value)

if (
    assumptions["Minimum_Tenure_Months"]
    > assumptions["Maximum_Tenure_Months"]
):
    raise ValueError("Invalid tenure boundaries.")

print("Assumption validation: PASS")


# Initialise the random number generator
rng = np.random.default_rng(random_seed)

# Generate customer identifiers
customer_ids = [
    f"C{i:04d}"
    for i in range(1, customer_count + 1)
]

# Allocate customer segments
customer_segments = rng.choice(
    segments,
    size=customer_count,
    p=segment_probabilities
)

# Create the customer DataFrame
customers = pd.DataFrame({
    "Customer_ID": customer_ids,
    "Customer_Segment": customer_segments
})

print("\nCustomer population generated.")
print(customers.head(10))

print("\nCustomer segment distribution:")
print(customers["Customer_Segment"].value_counts())



# Generate behavioural attributes
alpha = assumptions["Sensitivity_Alpha"]
beta = assumptions["Sensitivity_Beta"]

for column in [
    "Price_Sensitivity",
    "Time_Sensitivity",
    "Risk_Sensitivity",
    "Promotion_Responsiveness"
]:
    customers[column] = rng.beta(
        alpha, beta, customer_count
    ).round(3)

# Retrieve brand parameters from Excel
brand_parameters = {
    segment: (
        assumptions[f"{segment}_Brand_Alpha"],
        assumptions[f"{segment}_Brand_Beta"]
    )
    for segment in segments
}

customers["Brand_Preference"] = [
    round(
        rng.beta(*brand_parameters[segment]),
        3
    )
    for segment in customers["Customer_Segment"]
]

print("\nBehavioural attributes generated.")
print(customers.head(10))

print("\nBehavioural summary:")
print(customers.describe().round(3))


# Generate monthly ride opportunity frequency
average_frequency = float(
    assumptions["Monthly_Ride_Frequency"]
)

customers["Monthly_Ride_Frequency"] = rng.poisson(
    lam=average_frequency,
    size=customer_count
)

print("\nMonthly ride frequency summary:")
print(
    customers["Monthly_Ride_Frequency"]
    .describe()
    .round(3)
)


# Generate informal ride consideration

informal_probability = (
    assumptions["Informal_Ride_Max_Probability"]
    * (1 - customers["Risk_Sensitivity"])
    ** assumptions["Informal_Ride_Risk_Exponent"]
)

customers["Informal_Ride_Consideration"] = (
    rng.random(customer_count) < informal_probability
)

print("\nInformal ride consideration:")
print(
    customers["Informal_Ride_Consideration"]
    .value_counts()
)



# Generate observable customer attributes
customers["Customer_Tenure_Months"] = rng.integers(
    low=assumptions["Minimum_Tenure_Months"],
    high=assumptions["Maximum_Tenure_Months"] + 1,
    size=customer_count
)

membership_probability = assumptions[
    "Membership_Probability"
]

customers["Membership_Status"] = rng.choice(
    ["Member", "Non_Member"],
    size=customer_count,
    p=[
        membership_probability,
        1 - membership_probability
    ]
)

print("\nCustomer tenure summary:")
print(
    customers["Customer_Tenure_Months"]
    .describe()
    .round(2)
)

print("\nMembership distribution:")
print(
    customers["Membership_Status"]
    .value_counts()
)


# Validate generated customer dataset
print("\nValidating customer dataset...")

if len(customers) != customer_count:
    raise ValueError("Incorrect customer count.")

if not customers["Customer_ID"].is_unique:
    raise ValueError("Duplicate customer IDs detected.")

if customers.isna().any().any():
    raise ValueError("Missing customer values detected.")

if not customers["Customer_Segment"].isin(segments).all():
    raise ValueError("Invalid customer segment detected.")

sensitivity_columns = [
    "Price_Sensitivity",
    "Time_Sensitivity",
    "Risk_Sensitivity",
    "Promotion_Responsiveness",
    "Brand_Preference"
]

for column in sensitivity_columns:
    if not customers[column].between(0, 1).all():
        raise ValueError(
            f"Invalid sensitivity values in {column}."
        )

if not (
    customers["Monthly_Ride_Frequency"] >= 0
).all():
    raise ValueError("Invalid ride frequency detected.")

if not customers["Customer_Tenure_Months"].between(
    assumptions["Minimum_Tenure_Months"],
    assumptions["Maximum_Tenure_Months"]
).all():
    raise ValueError("Invalid customer tenure detected.")

if not customers["Membership_Status"].isin(
    ["Member", "Non_Member"]
).all():
    raise ValueError("Invalid membership status detected.")

print("Customer dataset validation: PASS")

print("\nCompleted customer dataset:")
print(customers.head(10).to_string(index=False))

print(f"\nTotal customers: {len(customers)}")
print(f"Total attributes: {len(customers.columns)}")

print(
    "Estimated monthly ride opportunities:",
    customers["Monthly_Ride_Frequency"].sum()
)


# Prepare workbook export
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

shutil.copy2(
    WORKBOOK_PATH,
    backup_path
)

print(f"Backup created: {backup_path}")

# Define temporary workbook location
temporary_path = PROJECT_DIR / (
    f"{WORKBOOK_PATH.stem}_{timestamp}_temp.xlsx"
)


# Open workbook for export
workbook = load_workbook(WORKBOOK_PATH)
worksheet = workbook[CUSTOMERS_SHEET]

# Remove existing table definitions
for table_name in list(worksheet.tables.keys()):
    del worksheet.tables[table_name]

# Clear previous customer records
worksheet.delete_rows(
    1,
    worksheet.max_row
)

# Write column headers
worksheet.append(
    customers.columns.tolist()
)

# Write customer records
for record in customers.itertuples(
    index=False,
    name=None
):
    worksheet.append(record)

# Determine Excel table boundaries
last_column = get_column_letter(
    len(customers.columns)
)

last_row = len(customers) + 1

table_range = f"A1:{last_column}{last_row}"

# Create structured Excel table
customer_table = Table(
    displayName="tblCustomers",
    ref=table_range
)

customer_table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False
)

worksheet.add_table(customer_table)

print(f"Customer table created: {table_range}")


# Format customer worksheet
worksheet.freeze_panes = "C2"

for column_number, column_name in enumerate(
    customers.columns,
    start=1
):
    column_letter = get_column_letter(
        column_number
    )

    worksheet.column_dimensions[
        column_letter
    ].width = max(
        len(column_name) + 3,
        18
    )

    worksheet.cell(
        row=1,
        column=column_number
    ).alignment = Alignment(
        vertical="center"
    )

# Format behavioural sensitivity scores
for column_number, column_name in enumerate(
    customers.columns,
    start=1
):
    if column_name in sensitivity_columns:
        for row_number in range(2, last_row + 1):
            worksheet.cell(
                row=row_number,
                column=column_number
            ).number_format = "0.000"

worksheet.row_dimensions[1].height = 25

print("Worksheet formatting completed.")


# Save temporary workbook
workbook.save(temporary_path)
workbook.close()

print(f"Temporary workbook saved: {temporary_path}")


# Reopen temporary workbook for verification
print("\nVerifying exported workbook...")

verification_workbook = load_workbook(
    temporary_path
)

try:
    verification_sheet = verification_workbook[
        CUSTOMERS_SHEET
    ]

    if "tblCustomers" not in verification_sheet.tables:
        raise ValueError("Customer table not found.")

    verification_table = verification_sheet.tables[
        "tblCustomers"
    ]

    if verification_table.ref != table_range:
        raise ValueError("Incorrect table range.")

    exported_rows = list(
        verification_sheet.values
    )

    exported_headers = list(exported_rows[0])

    if exported_headers != customers.columns.tolist():
        raise ValueError("Exported headers do not match.")

    exported_customers = pd.DataFrame(
        exported_rows[1:],
        columns=exported_headers
    )

    if len(exported_customers) != customer_count:
        raise ValueError("Exported customer count is incorrect.")

    if not exported_customers["Customer_ID"].is_unique:
        raise ValueError("Duplicate exported customer IDs.")

    # Compare every exported record with the original
    pd.testing.assert_frame_equal(
        customers.reset_index(drop=True),
        exported_customers.reset_index(drop=True),
        check_dtype=False
    )

    print("Exported customer records: PASS")
    print("Full dataset comparison: PASS")

finally:
    verification_workbook.close()


# Replace original workbook after verification
temporary_path.replace(WORKBOOK_PATH)

print("\nExcel export completed successfully.")
print(f"Workbook: {WORKBOOK_PATH}")
print(f"Backup: {backup_path}")
print(f"Customer records exported: {customer_count}")
print(f"Excel table: tblCustomers")
print(f"Table range: {table_range}")
