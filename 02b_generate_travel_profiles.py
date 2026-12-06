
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
ASSUMPTIONS_TABLE = "tblAssumptions"

CUSTOMERS_SHEET = "02_Customers"
CUSTOMERS_TABLE = "tblCustomers"

LOCATIONS_SHEET = "04_Locations"
LOCATIONS_TABLE = "tblLocations"

PROFILES_SHEET = "05_Customer_Travel_Profiles"
PROFILES_TABLE = "tblCustomerTravelProfiles"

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


# Retrieve model inputs
workbook = load_workbook(
    WORKBOOK_PATH,
    data_only=True
)

try:
    assumptions_df = read_excel_table(
        workbook,
        ASSUMPTIONS_SHEET,
        ASSUMPTIONS_TABLE
    )

    customers = read_excel_table(
        workbook,
        CUSTOMERS_SHEET,
        CUSTOMERS_TABLE
    )

    locations = read_excel_table(
        workbook,
        LOCATIONS_SHEET,
        LOCATIONS_TABLE
    )

finally:
    workbook.close()

if assumptions_df["Parameter"].duplicated().any():
    raise ValueError("Duplicate assumption names.")

assumptions = dict(
    zip(
        assumptions_df["Parameter"],
        assumptions_df["Value"]
    )
)

print("\nModel inputs retrieved.")
print(f"Assumptions: {len(assumptions)}")
print(f"Customers: {len(customers)}")
print(f"Locations: {len(locations)}")


# Validate model inputs
print("\nValidating model inputs...")

customer_count = assumptions["Customer_Count"]
random_seed = assumptions["Travel_Profile_Random_Seed"]

if not np.isfinite(customer_count):
    raise ValueError("Invalid customer count.")

if customer_count <= 0 or customer_count % 1 != 0:
    raise ValueError("Customer count must be a positive integer.")

if not np.isfinite(random_seed):
    raise ValueError("Invalid random seed.")

if random_seed < 0 or random_seed % 1 != 0:
    raise ValueError("Random seed must be a non-negative integer.")

customer_count = int(customer_count)
random_seed = int(random_seed)

if len(customers) != customer_count:
    raise ValueError("Customer count mismatch.")

if not customers["Customer_ID"].is_unique:
    raise ValueError("Duplicate customer IDs.")

if customers["Customer_ID"].isna().any():
    raise ValueError("Missing customer IDs.")

if locations.empty:
    raise ValueError("Location master is empty.")

if not locations["Location_ID"].is_unique:
    raise ValueError("Duplicate location IDs.")

if locations.isna().any().any():
    raise ValueError("Missing location values.")

if not locations["Latitude"].between(-90, 90).all():
    raise ValueError("Invalid latitude values.")

if not locations["Longitude"].between(-180, 180).all():
    raise ValueError("Invalid longitude values.")

if not locations["Selection_Weight"].between(1, 5).all():
    raise ValueError("Invalid location selection weights.")

print("Customer and location validation: PASS")


# Reusable probability validation function
def validate_probabilities(name, probabilities):

    probabilities = np.asarray(
        probabilities,
        dtype=float
    )

    if not np.isfinite(probabilities).all():
        raise ValueError(
            f"{name}: non-finite probabilities."
        )

    if not (
        (probabilities >= 0) &
        (probabilities <= 1)
    ).all():
        raise ValueError(
            f"{name}: probabilities must be between 0 and 1."
        )

    if not np.isclose(probabilities.sum(), 1):
        raise ValueError(
            f"{name}: probabilities must sum to 1."
        )

    return probabilities / probabilities.sum()


# Employment categories
employment_categories = [
    "Employed",
    "Self_Employed",
    "Student",
    "Not_Employed"
]

employment_probabilities = validate_probabilities(
    "Employment",
    [
        assumptions[f"{category}_Probability"]
        for category in employment_categories
    ]
)

# Work schedule categories
schedule_categories = [
    "Conventional",
    "Shift",
    "Flexible"
]

schedule_probabilities = {}

for employment in ["Employed", "Self_Employed"]:

    schedule_probabilities[employment] = (
        validate_probabilities(
            employment,
            [
                assumptions[f"{employment}_{schedule}"]
                for schedule in schedule_categories
            ]
        )
    )

print("Employment probability validation: PASS")
print("Work schedule probability validation: PASS")


# Retrieve geographical distance-decay parameters
distance_decay = {
    "Work": float(assumptions["Work_Distance_Decay"]),
    "Education": float(assumptions["Education_Distance_Decay"]),
    "Retail": float(assumptions["Retail_Distance_Decay"]),
    "Dining": float(assumptions["Dining_Distance_Decay"]),
    "Recreation": float(assumptions["Recreation_Distance_Decay"])
}

for name, value in distance_decay.items():

    if not np.isfinite(value) or value <= 0:
        raise ValueError(
            f"{name}: distance-decay scale must be positive."
        )

# Define eligible location categories
work_location_types = [
    "COM", "IND", "RET", "MED", "EDU",
    "FNB", "HTL", "TRN", "AIR", "REC"
]

required_location_types = set(
    work_location_types + ["RES"]
)

available_location_types = set(
    locations["Location_Type"]
)

if not required_location_types.issubset(
    available_location_types
):
    raise ValueError("Required location types are missing.")

print("Geographical assumption validation: PASS")
print("Model input validation: PASS")


# Calculate geographical distance in kilometres
def haversine_distance(lat1, lon1, lat2, lon2):

    earth_radius_km = 6371.0

    lat1 = np.radians(lat1)
    lon1 = np.radians(lon1)

    lat2 = np.radians(lat2)
    lon2 = np.radians(lon2)

    delta_lat = lat2 - lat1
    delta_lon = lon2 - lon1

    a = (
        np.sin(delta_lat / 2) ** 2
        + np.cos(lat1)
        * np.cos(lat2)
        * np.sin(delta_lon / 2) ** 2
    )

    a = np.clip(a, 0, 1)

    distance = (
        2
        * earth_radius_km
        * np.arcsin(np.sqrt(a))
    )

    return distance


# Unit tests for geographical distance function
print("\nTesting geographical distance function...")

same_location_distance = haversine_distance(
    1.3530, 103.9450,
    1.3530, 103.9450
)

if not np.isclose(same_location_distance, 0):
    raise ValueError("Same-location distance test failed.")

forward_distance = haversine_distance(
    1.3530, 103.9450,
    1.2840, 103.8510
)

reverse_distance = haversine_distance(
    1.2840, 103.8510,
    1.3530, 103.9450
)

if not np.isclose(forward_distance, reverse_distance):
    raise ValueError("Distance symmetry test failed.")

if not 12 < forward_distance < 14:
    raise ValueError("Reference distance test failed.")

print("Same-location distance test: PASS")
print("Distance symmetry test: PASS")
print("Reference distance test: PASS")

print(
    f"Tampines to CBD distance: "
    f"{forward_distance:.2f} km"
)


# Initialise random number generator
rng = np.random.default_rng(random_seed)


# Select a location using weighted probabilities
def select_location(
    eligible_types,
    origin=None,
    decay_scale=None
):

    candidates = locations[
        locations["Location_Type"].isin(
            eligible_types
        )
    ]

    if candidates.empty:
        raise ValueError(
            f"No eligible locations: {eligible_types}"
        )

    selection_weights = candidates[
        "Selection_Weight"
    ].to_numpy(dtype=float)

    # Apply distance adjustment when an origin is supplied
    if origin is not None:

        if decay_scale is None or decay_scale <= 0:
            raise ValueError("Invalid distance-decay scale.")

        distances = haversine_distance(
            origin["Latitude"],
            origin["Longitude"],
            candidates["Latitude"].to_numpy(),
            candidates["Longitude"].to_numpy()
        )

        # Numerically stable distance adjustment
        log_weights = (
            np.log(selection_weights)
            - distances / decay_scale
        )

        selection_weights = np.exp(
            log_weights - log_weights.max()
        )

    # Convert weights into probabilities
    probabilities = (
        selection_weights
        / selection_weights.sum()
    )

    selected_location = rng.choice(
        candidates["Location_ID"].to_numpy(),
        p=probabilities
    )

    return selected_location


# Initialise customer travel profiles
print("\nGenerating customer travel profiles...")

profiles = pd.DataFrame({
    "Customer_ID": customers["Customer_ID"].copy()
})

# Generate employment status
profiles["Employment_Status"] = rng.choice(
    employment_categories,
    size=len(profiles),
    p=employment_probabilities
)

# Generate conditional work schedules
work_schedules = []

for employment in profiles["Employment_Status"]:

    if employment in schedule_probabilities:

        schedule = rng.choice(
            schedule_categories,
            p=schedule_probabilities[employment]
        )

    else:
        schedule = None

    work_schedules.append(schedule)

profiles["Work_Schedule_Type"] = work_schedules

print("Employment statuses generated.")
print("Work schedules generated.")


# Create location lookup indexed by Location_ID
location_lookup = locations.set_index(
    "Location_ID"
)

# Prepare destination storage
home_locations = []
work_locations = []
education_locations = []
retail_locations = []
dining_locations = []
recreation_locations = []


# Generate persistent customer locations
for employment in profiles["Employment_Status"]:

    # Assign home location
    home_id = select_location(["RES"])

    home = location_lookup.loc[home_id]

    home_locations.append(home_id)

    # Assign workplace where applicable
    if employment in ["Employed", "Self_Employed"]:

        work_id = select_location(
            work_location_types,
            origin=home,
            decay_scale=distance_decay["Work"]
        )

    else:
        work_id = None

    work_locations.append(work_id)

    # Assign education location where applicable
    if employment == "Student":

        education_id = select_location(
            ["EDU"],
            origin=home,
            decay_scale=distance_decay["Education"]
        )

    else:
        education_id = None

    education_locations.append(education_id)

    # Assign preferred retail location
    retail_id = select_location(
        ["RET"],
        origin=home,
        decay_scale=distance_decay["Retail"]
    )

    retail_locations.append(retail_id)

    # Assign preferred dining location
    dining_id = select_location(
        ["FNB"],
        origin=home,
        decay_scale=distance_decay["Dining"]
    )

    dining_locations.append(dining_id)

    # Assign preferred recreation location
    recreation_id = select_location(
        ["REC"],
        origin=home,
        decay_scale=distance_decay["Recreation"]
    )

    recreation_locations.append(recreation_id)


# Attach generated locations to travel profiles
profiles["Home_Location_ID"] = home_locations
profiles["Work_Location_ID"] = work_locations
profiles["Education_Location_ID"] = education_locations

profiles["Preferred_Retail_Location_ID"] = retail_locations
profiles["Preferred_Dining_Location_ID"] = dining_locations

profiles["Preferred_Recreation_Location_ID"] = (
    recreation_locations
)

print("Persistent customer locations generated.")


# Validate generated travel profiles
print("\nValidating generated travel profiles...")

if len(profiles) != customer_count:
    raise ValueError("Travel profile count mismatch.")

if not profiles["Customer_ID"].is_unique:
    raise ValueError("Duplicate travel profile IDs.")

if not profiles["Customer_ID"].equals(
    customers["Customer_ID"]
):
    raise ValueError("Customer ID alignment mismatch.")

if not profiles["Employment_Status"].isin(
    employment_categories
).all():
    raise ValueError("Invalid employment status.")

# Fields that must never be missing
required_fields = [
    "Customer_ID",
    "Employment_Status",
    "Home_Location_ID",
    "Preferred_Retail_Location_ID",
    "Preferred_Dining_Location_ID",
    "Preferred_Recreation_Location_ID"
]

if profiles[required_fields].isna().any().any():
    raise ValueError("Missing mandatory travel profile values.")

# Identify applicable customer populations
working = profiles["Employment_Status"].isin(
    ["Employed", "Self_Employed"]
)

students = (
    profiles["Employment_Status"] == "Student"
)

# Validate workplace eligibility
if profiles.loc[
    working, "Work_Location_ID"
].isna().any():
    raise ValueError("Missing workplace for working customer.")

if profiles.loc[
    ~working, "Work_Location_ID"
].notna().any():
    raise ValueError("Unexpected workplace assignment.")

# Validate work schedules
if not profiles.loc[
    working, "Work_Schedule_Type"
].isin(schedule_categories).all():
    raise ValueError("Invalid work schedule.")

if profiles.loc[
    ~working, "Work_Schedule_Type"
].notna().any():
    raise ValueError("Unexpected work schedule.")

# Validate education eligibility
if profiles.loc[
    students, "Education_Location_ID"
].isna().any():
    raise ValueError("Missing education location.")

if profiles.loc[
    ~students, "Education_Location_ID"
].notna().any():
    raise ValueError("Unexpected education location.")

print("Customer profile structure: PASS")
print("Employment eligibility: PASS")
print("Work schedule eligibility: PASS")
print("Education eligibility: PASS")


# Validate location references and categories
location_rules = {
    "Home_Location_ID": ["RES"],
    "Work_Location_ID": work_location_types,
    "Education_Location_ID": ["EDU"],
    "Preferred_Retail_Location_ID": ["RET"],
    "Preferred_Dining_Location_ID": ["FNB"],
    "Preferred_Recreation_Location_ID": ["REC"]
}

for column, eligible_types in location_rules.items():

    assigned_locations = profiles[column].dropna()

    if not assigned_locations.isin(
        location_lookup.index
    ).all():
        raise ValueError(
            f"{column}: unknown location ID."
        )

    assigned_types = assigned_locations.map(
        location_lookup["Location_Type"]
    )

    if not assigned_types.isin(eligible_types).all():
        raise ValueError(
            f"{column}: incorrect location type."
        )

print("Location reference validation: PASS")
print("Location category validation: PASS")
print("Generated travel profile validation: PASS")


# Display generated travel profile summaries
print("\nTravel profile preview:")
print(profiles.head(10).to_string(index=False))

print("\nEmployment distribution:")
print(profiles["Employment_Status"].value_counts())

print("\nEmployment percentages:")
print(
    profiles["Employment_Status"]
    .value_counts(normalize=True)
    .mul(100)
    .round(2)
)

print("\nWork schedule distribution:")
print(
    profiles["Work_Schedule_Type"]
    .value_counts(dropna=False)
)

print("\nWork schedules by employment status:")
print(
    pd.crosstab(
        profiles["Employment_Status"],
        profiles["Work_Schedule_Type"]
    )
)

print("\nHome region distribution:")

home_regions = profiles["Home_Location_ID"].map(
    location_lookup["Region"]
)

print(home_regions.value_counts())

# Calculate geographical distance diagnostics
print("\nDestination distance diagnostics (KM):")

for column in location_rules:

    if column == "Home_Location_ID":
        continue

    applicable = profiles[column].notna()

    if not applicable.any():
        print(f"{column}: no applicable customers")
        continue

    origins = location_lookup.loc[
        profiles.loc[applicable, "Home_Location_ID"]
    ]

    destinations = location_lookup.loc[
        profiles.loc[applicable, column]
    ]

    distances = haversine_distance(
        origins["Latitude"].to_numpy(),
        origins["Longitude"].to_numpy(),
        destinations["Latitude"].to_numpy(),
        destinations["Longitude"].to_numpy()
    )

    print(
        f"{column}: "
        f"Mean={distances.mean():.2f}, "
        f"Median={np.median(distances):.2f}, "
        f"Min={distances.min():.2f}, "
        f"Max={distances.max():.2f}"
    )

print(f"\nTotal travel profiles: {len(profiles)}")
print(f"Random seed: {random_seed}")

print("\nTravel profile generation completed successfully.")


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

worksheet = workbook[PROFILES_SHEET]

# Remove existing output tables
for table_name in list(worksheet.tables.keys()):

    del worksheet.tables[table_name]

# Clear previous worksheet contents
worksheet.delete_rows(
    1,
    worksheet.max_row
)

print("Travel profile output area cleared.")


# Prepare missing values for Excel
export_profiles = profiles.astype(object).where(
    profiles.notna(),
    None
)

# Write column headers
worksheet.append(
    list(export_profiles.columns)
)

# Write travel profile records
for record in export_profiles.itertuples(
    index=False,
    name=None
):

    worksheet.append(record)

print(
    f"Travel profile records written: "
    f"{len(export_profiles)}"
)


# Create travel profile Excel table
last_row = len(export_profiles) + 1

last_column = get_column_letter(
    len(export_profiles.columns)
)

table_reference = (
    f"A1:{last_column}{last_row}"
)

profile_table = Table(
    displayName=PROFILES_TABLE,
    ref=table_reference
)

profile_table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False
)

worksheet.add_table(profile_table)

print(
    f"Travel profile table created: "
    f"{table_reference}"
)

# Format worksheet
worksheet.freeze_panes = "B2"

worksheet.row_dimensions[1].height = 25

for column_number, column_name in enumerate(
    export_profiles.columns,
    start=1
):

    column_letter = get_column_letter(
        column_number
    )

    maximum_length = max(
        len(column_name),
        export_profiles[column_name]
        .fillna("")
        .astype(str)
        .str.len()
        .max()
    )

    worksheet.column_dimensions[
        column_letter
    ].width = max(
        maximum_length + 3,
        18
    )

    worksheet.cell(
        row=1,
        column=column_number
    ).alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

print("Travel profile table formatting completed.")


# Save temporary workbook
workbook.save(temporary_path)

workbook.close()

print(
    f"Temporary workbook saved: "
    f"{temporary_path}"
)


# Verify exported workbook
print("\nVerifying exported workbook...")

verification_workbook = load_workbook(
    temporary_path,
    data_only=True
)

try:

    verification_sheet = (
        verification_workbook[PROFILES_SHEET]
    )

    actual_table_reference = (
        verification_sheet
        .tables[PROFILES_TABLE]
        .ref
    )

    if actual_table_reference != table_reference:
        raise ValueError(
            "Exported travel profile table range mismatch."
        )

    print("Travel profile table range validation: PASS")

    verified_profiles = read_excel_table(
        verification_workbook,
        PROFILES_SHEET,
        PROFILES_TABLE
    )

    # Standardise missing values for comparison
    expected_profiles = (
        export_profiles.astype(object)
        .where(export_profiles.notna(), None)
        .reset_index(drop=True)
    )

    actual_profiles = (
        verified_profiles.astype(object)
        .where(verified_profiles.notna(), None)
        .reset_index(drop=True)
    )

    pd.testing.assert_frame_equal(
        expected_profiles,
        actual_profiles,
        check_dtype=False
    )

    print("Full travel profile dataset comparison: PASS")

    # Verify upstream datasets
    verified_assumptions = read_excel_table(
        verification_workbook,
        ASSUMPTIONS_SHEET,
        ASSUMPTIONS_TABLE
    )

    verified_customers = read_excel_table(
        verification_workbook,
        CUSTOMERS_SHEET,
        CUSTOMERS_TABLE
    )

    verified_locations = read_excel_table(
        verification_workbook,
        LOCATIONS_SHEET,
        LOCATIONS_TABLE
    )

    input_comparisons = [
        (
            "Assumptions",
            assumptions_df,
            verified_assumptions
        ),
        (
            "Customer dataset",
            customers,
            verified_customers
        ),
        (
            "Location master",
            locations,
            verified_locations
        )
    ]

    for name, original, verified in input_comparisons:

        pd.testing.assert_frame_equal(
            original.reset_index(drop=True),
            verified.reset_index(drop=True),
            check_dtype=False
        )

        print(f"{name} preservation: PASS")

finally:

    verification_workbook.close()


# Replace original workbook after verification
temporary_path.replace(WORKBOOK_PATH)

print("\nExcel export completed successfully.")

print(f"Workbook: {WORKBOOK_PATH}")
print(f"Backup: {backup_path}")
print(f"Travel profiles exported: {len(export_profiles)}")
print(f"Excel table: {PROFILES_TABLE}")
print(f"Table range: {table_reference}")

