
# ============================================================
# COMPETITIVE CUSTOMER ENGAGEMENT MODEL
# Module 04: Platform Quotation Generation
# Version 1.0
# ============================================================

from pathlib import Path
from datetime import datetime

import shutil
import pandas as pd
import numpy as np

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment


# ============================================================
# SECTION 1: CONFIGURATION
# ============================================================

PROJECT_DIR = Path(__file__).resolve().parent

WORKBOOK_PATH = (
    PROJECT_DIR /
    "Competitive_Customer_Engagement_Model_v1.xlsx"
)

OUTPUT_SHEET = "08_Platform_Quotations"
OUTPUT_TABLE = "tblPlatformQuotations"

PLATFORMS = [
    "Grab",
    "Licensed_Competitor",
    "Informal_Ride"
]

OUTPUT_COLUMNS = [
    "Quotation_ID",
    "Opportunity_ID",
    "Marketplace_ID",
    "Platform",
    "Base_Fare",
    "Distance_Charge",
    "Duration_Charge",
    "Surge_Multiplier",
    "Price_Variation",
    "Quoted_Fare",
    "Availability_Probability",
    "Is_Available",
    "Pickup_ETA_Minutes"
]

UPSTREAM_TABLES = [
    ("01_Assumptions", "tblAssumptions"),
    ("02_Customers", "tblCustomers"),
    ("03_Ride_Opportunities", "tblRideOpportunities"),
    ("04_Locations", "tblLocations"),
    ("04_Locations", "tblZones"),
    ("04_Locations", "tblLocationWeights"),
    ("05_Customer_Travel_Profiles",
     "tblCustomerTravelProfiles"),
    ("06_Journey_Purpose_Rules",
     "tblJourneyPurposes"),
    ("06_Journey_Purpose_Rules",
     "tblPurposeWeights"),
    ("06_Journey_Purpose_Rules",
     "tblUrgencyWeights"),
    ("06_Journey_Purpose_Rules",
     "tblPurposeTimeWeights"),
    ("07_Marketplace_Conditions",
     "tblMarketplaceConditions")
]


# ============================================================
# SECTION 2: HELPER FUNCTIONS
# ============================================================

def require(condition, message):

    if not condition:
        raise ValueError(message)


def read_excel_table(workbook, sheet_name, table_name):

    worksheet = workbook[sheet_name]

    table_range = worksheet.tables[table_name].ref

    rows = [
        [cell.value for cell in row]
        for row in worksheet[table_range]
    ]

    return pd.DataFrame(
        rows[1:],
        columns=rows[0]
    )


def get_parameter(name, minimum=None, maximum=None):

    value = float(assumptions[name])

    require(
        np.isfinite(value),
        f"Invalid parameter: {name}"
    )

    if minimum is not None:

        require(
            value >= minimum,
            f"Parameter below minimum: {name}"
        )

    if maximum is not None:

        require(
            value <= maximum,
            f"Parameter above maximum: {name}"
        )

    return value


def get_positive_parameter(name):

    value = get_parameter(name)

    require(
        value > 0,
        f"Parameter must be positive: {name}"
    )

    return value


def get_variation_bounds(prefix):

    lower = get_positive_parameter(
        f"{prefix}_Min"
    )

    upper = get_positive_parameter(
        f"{prefix}_Max"
    )

    require(
        lower <= 1 <= upper,
        f"Invalid variation bounds: {prefix}"
    )

    return lower, upper


def formula_snapshot(workbook):

    formulas = {}

    for worksheet in workbook.worksheets:

        if worksheet.title == OUTPUT_SHEET:
            continue

        for row in worksheet.iter_rows():

            for cell in row:

                if cell.data_type == "f":

                    value = cell.value

                    if isinstance(value, str):

                        normalised = ("StandardFormula", value)

                    else:

                        normalised = (
                            type(value).__name__,
                            dict(vars(value))
                        )

                    formulas[
                        (worksheet.title, cell.coordinate)
                    ] = normalised

    return formulas

# ============================================================
# SECTION 3: RETRIEVE WORKBOOK INPUTS
# ============================================================

print("\nRetrieving workbook inputs...")

require(
    WORKBOOK_PATH.exists(),
    "Project workbook not found."
)

source_workbook = load_workbook(
    WORKBOOK_PATH,
    data_only=True
)

snapshots = {}

try:

    for sheet_name, table_name in UPSTREAM_TABLES:

        snapshots[(sheet_name, table_name)] = {

            "data": read_excel_table(
                source_workbook,
                sheet_name,
                table_name
            ),

            "range": source_workbook[
                sheet_name
            ].tables[table_name].ref

        }

finally:

    source_workbook.close()


assumptions_df = snapshots[
    ("01_Assumptions", "tblAssumptions")
]["data"]

ride_opportunities = snapshots[
    ("03_Ride_Opportunities", "tblRideOpportunities")
]["data"].copy()

locations = snapshots[
    ("04_Locations", "tblLocations")
]["data"]

marketplace = snapshots[
    ("07_Marketplace_Conditions",
     "tblMarketplaceConditions")
]["data"].copy()


require(
    assumptions_df["Parameter"].is_unique,
    "Duplicate assumption names."
)

require(
    assumptions_df["Parameter_ID"].is_unique,
    "Duplicate assumption IDs."
)

assumptions = dict(zip(
    assumptions_df["Parameter"],
    assumptions_df["Value"]
))

print(f"Assumptions: {len(assumptions_df):,}")
print(f"Ride opportunities: {len(ride_opportunities):,}")
print(f"Locations: {len(locations):,}")
print(f"Marketplace conditions: {len(marketplace):,}")
print(f"Upstream tables captured: {len(snapshots)}")


# ============================================================
# SECTION 4: VALIDATE AND LOAD PARAMETERS
# ============================================================

print("\nValidating quotation parameters...")

seed = get_parameter(
    "Quotation_Random_Seed",
    minimum=0
)

require(
    seed.is_integer(),
    "Quotation random seed must be an integer."
)

rng = np.random.default_rng(int(seed))

pricing = {}

for prefix in ["Grab", "Competitor"]:

    pricing[prefix] = {

        "base": get_positive_parameter(
            f"{prefix}_Base_Fare"
        ),

        "minimum": get_positive_parameter(
            f"{prefix}_Minimum_Fare"
        ),

        "distance_rate": get_positive_parameter(
            f"{prefix}_Distance_Rate"
        ),

        "duration_rate": get_positive_parameter(
            f"{prefix}_Duration_Rate"
        ),

        "surge_response": get_parameter(
            f"{prefix}_Surge_Responsiveness",
            minimum=0
        ),

        "maximum_surge": get_parameter(
            f"{prefix}_Maximum_Surge",
            minimum=1
        ),

        "variation": get_variation_bounds(
            f"{prefix}_Price_Variation"
        )

    }


informal_pricing = {

    "minimum": get_positive_parameter(
        "Informal_Minimum_Fare"
    ),

    "relative_factor": get_positive_parameter(
        "Informal_Relative_Price_Factor"
    ),

    "variation": get_variation_bounds(
        "Informal_Price_Variation"
    )

}


availability = {}
eta = {}

for prefix in ["Grab", "Competitor", "Informal"]:

    availability[prefix] = {

        "baseline": get_parameter(
            f"{prefix}_Baseline_Availability",
            minimum=0,
            maximum=1
        ),

        "exponent": get_parameter(
            f"{prefix}_Availability_Exponent",
            minimum=0
        )

    }

    eta[prefix] = {

        "baseline": get_positive_parameter(
            f"{prefix}_Baseline_ETA"
        ),

        "exponent": get_parameter(
            f"{prefix}_ETA_Exponent",
            minimum=0
        ),

        "variation": get_variation_bounds(
            f"{prefix}_ETA_Variation"
        ),

        "minimum": get_positive_parameter(
            f"{prefix}_Minimum_ETA"
        )

    }


print("Quotation parameter validation: PASS")


# ============================================================
# SECTION 5: INTEGRATE RIDE AND MARKETPLACE DATA
# ============================================================

print("\nIntegrating ride opportunities and marketplace...")

require(
    len(ride_opportunities) > 0,
    "Ride opportunity dataset is empty."
)

require(
    ride_opportunities["Opportunity_ID"].notna().all()
    and ride_opportunities["Opportunity_ID"].is_unique,
    "Invalid opportunity primary keys."
)

require(
    locations["Location_ID"].notna().all()
    and locations["Location_ID"].is_unique,
    "Invalid location primary keys."
)

require(
    marketplace["Marketplace_ID"].notna().all()
    and marketplace["Marketplace_ID"].is_unique,
    "Invalid marketplace primary keys."
)

region_lookup = locations.set_index(
    "Location_ID"
)["Region"]

ride_opportunities["Pickup_Region"] = (
    ride_opportunities["Pickup_Location_ID"]
    .map(region_lookup)
)

require(
    ride_opportunities["Pickup_Region"].notna().all(),
    "Unmapped pickup regions."
)

ride_opportunities["Journey_Date"] = pd.to_datetime(
    ride_opportunities["Journey_Date"]
)

marketplace["Marketplace_Date"] = pd.to_datetime(
    marketplace["Marketplace_Date"]
)

marketplace_reference = marketplace[[
    "Marketplace_ID",
    "Marketplace_Date",
    "Region",
    "Hour",
    "Time_Period",
    "Marketplace_Pressure"
]].rename(columns={

    "Marketplace_Date": "Journey_Date",
    "Region": "Pickup_Region",
    "Hour": "Departure_Hour",
    "Time_Period": "Marketplace_Time_Period"

})

integration_keys = [
    "Journey_Date",
    "Pickup_Region",
    "Departure_Hour"
]

integrated = ride_opportunities.merge(

    marketplace_reference,

    on=integration_keys,

    how="left",

    validate="many_to_one",

    indicator=True

)

require(
    len(integrated) == len(ride_opportunities),
    "Opportunity count changed during integration."
)

require(
    integrated["_merge"].eq("both").all(),
    "Marketplace coverage is incomplete."
)

require(
    integrated["Time_Period"].eq(
        integrated["Marketplace_Time_Period"]
    ).all(),
    "Marketplace time period mismatch."
)

require(
    integrated["Marketplace_ID"].notna().all(),
    "Missing marketplace references."
)

distance = integrated["Distance_KM"].to_numpy(
    dtype=float
)

duration = integrated[
    "Estimated_Duration_Minutes"
].to_numpy(dtype=float)

pressure = integrated[
    "Marketplace_Pressure"
].to_numpy(dtype=float)

for name, values in [

    ("Distance", distance),
    ("Duration", duration),
    ("Pressure", pressure)

]:

    require(
        np.isfinite(values).all()
        and (values > 0).all(),
        f"Invalid {name} values."
    )

opportunity_count = len(integrated)

expected_records = opportunity_count * len(PLATFORMS)

print(f"Integrated opportunities: {opportunity_count:,}")
print("Marketplace integration: PASS")


# ============================================================
# SECTION 6: GENERATE PLATFORM QUOTATIONS
# ============================================================

print("\nGenerating platform quotations...")

quotation_frames = []

platform_prefixes = {

    "Grab": "Grab",
    "Licensed_Competitor": "Competitor",
    "Informal_Ride": "Informal"

}

minimum_fares = {}


for platform in PLATFORMS:

    prefix = platform_prefixes[platform]

    if platform == "Informal_Ride":

        reference = pricing["Grab"]

        factor = informal_pricing["relative_factor"]

        base_fare = np.full(
            opportunity_count,
            reference["base"] * factor
        )

        distance_charge = (
            distance *
            reference["distance_rate"] *
            factor
        )

        duration_charge = (
            duration *
            reference["duration_rate"] *
            factor
        )

        surge = np.ones(opportunity_count)

        minimum_fare = informal_pricing["minimum"]

        price_lower, price_upper = (
            informal_pricing["variation"]
        )

    else:

        parameters = pricing[prefix]

        base_fare = np.full(
            opportunity_count,
            parameters["base"]
        )

        distance_charge = (
            distance *
            parameters["distance_rate"]
        )

        duration_charge = (
            duration *
            parameters["duration_rate"]
        )

        surge = np.minimum(

            parameters["maximum_surge"],

            1 + parameters["surge_response"] *
            np.maximum(0, pressure - 1)

        )

        minimum_fare = parameters["minimum"]

        price_lower, price_upper = (
            parameters["variation"]
        )


    minimum_fares[platform] = minimum_fare

    price_variation = rng.uniform(

        price_lower,

        price_upper,

        size=opportunity_count

    )

    quoted_fare = np.round(

        np.maximum(

            minimum_fare,

            (
                base_fare +
                distance_charge +
                duration_charge
            ) * surge * price_variation

        ),

        2

    )


    # Calculate availability probability.

    availability_parameters = availability[prefix]

    availability_probability = np.clip(

        availability_parameters["baseline"] /

        np.power(
            pressure,
            availability_parameters["exponent"]
        ),

        0,

        1

    )


    # Convert probability into simulated availability.

    is_available = (

        rng.random(opportunity_count)

        < availability_probability

    )


    # Calculate pickup ETA.

    eta_parameters = eta[prefix]

    eta_lower, eta_upper = eta_parameters["variation"]

    eta_variation = rng.uniform(

        eta_lower,

        eta_upper,

        size=opportunity_count

    )

    pickup_eta = np.ceil(

        np.maximum(

            eta_parameters["minimum"],

            eta_parameters["baseline"] *

            np.power(
                pressure,
                eta_parameters["exponent"]
            ) *

            eta_variation

        )

    ).astype(int)


    # Unavailable alternatives have no valid pickup ETA.

    pickup_eta = pd.Series(
        pickup_eta,
        dtype="Int64"
    ).where(is_available, pd.NA)


    platform_quotations = pd.DataFrame({

        "Opportunity_ID":
            integrated["Opportunity_ID"].to_numpy(),

        "Marketplace_ID":
            integrated["Marketplace_ID"].to_numpy(),

        "Platform": platform,

        "Base_Fare": base_fare,

        "Distance_Charge": distance_charge,

        "Duration_Charge": duration_charge,

        "Surge_Multiplier": surge,

        "Price_Variation": price_variation,

        "Quoted_Fare": quoted_fare,

        "Availability_Probability":
            availability_probability,

        "Is_Available": is_available,

        "Pickup_ETA_Minutes": pickup_eta

    })


    quotation_frames.append(platform_quotations)

    print(
        f"{platform}: "
        f"{len(platform_quotations):,} records generated."
    )


quotations = pd.concat(
    quotation_frames,
    ignore_index=True
)

quotations["Platform_Order"] = quotations[
    "Platform"
].map({

    platform: index

    for index, platform in enumerate(PLATFORMS)

})

quotations = quotations.sort_values(

    ["Opportunity_ID", "Platform_Order"]

).reset_index(drop=True)

quotations.insert(

    0,

    "Quotation_ID",

    [
        f"QT{i:06d}"

        for i in range(1, len(quotations) + 1)
    ]

)

quotations = quotations[OUTPUT_COLUMNS].copy()

print(f"Total quotations: {len(quotations):,}")


# ============================================================
# SECTION 7: AUTOMATED VALIDATION
# ============================================================

print("\nValidating quotation dataset...")

test_count = 0


def test(condition, description):

    global test_count

    require(condition, description)

    test_count += 1

    print(f"{test_count:02d} - {description}: PASS")


test(
    quotations.columns.tolist() == OUTPUT_COLUMNS,
    "Output schema"
)

test(
    len(quotations) == expected_records,
    "Quotation record count"
)

test(
    quotations["Quotation_ID"].is_unique,
    "Quotation primary key integrity"
)

test(
    not quotations.duplicated(
        ["Opportunity_ID", "Platform"]
    ).any(),
    "Opportunity-platform uniqueness"
)

test(
    set(quotations["Platform"]) == set(PLATFORMS),
    "Platform category integrity"
)

test(
    quotations.groupby(
        "Opportunity_ID"
    ).size().eq(len(PLATFORMS)).all(),
    "Three alternatives per opportunity"
)

test(
    set(quotations["Opportunity_ID"])
    == set(integrated["Opportunity_ID"]),
    "Opportunity reference integrity"
)

expected_marketplace = quotations[
    "Opportunity_ID"
].map(
    integrated.set_index(
        "Opportunity_ID"
    )["Marketplace_ID"]
)

test(
    quotations["Marketplace_ID"].eq(
        expected_marketplace
    ).all(),
    "Marketplace reference integrity"
)

required_columns = [

    column

    for column in OUTPUT_COLUMNS

    if column != "Pickup_ETA_Minutes"

]

test(
    not quotations[required_columns].isna().any().any(),
    "Required field completeness"
)

numeric_columns = [
    "Base_Fare",
    "Distance_Charge",
    "Duration_Charge",
    "Surge_Multiplier",
    "Price_Variation",
    "Quoted_Fare",
    "Availability_Probability"
]

test(
    np.isfinite(
        quotations[numeric_columns].to_numpy(dtype=float)
    ).all(),
    "Numerical integrity"
)

test(
    quotations["Availability_Probability"]
    .between(0, 1).all(),
    "Availability probability boundaries"
)

test(
    pd.api.types.is_bool_dtype(
        quotations["Is_Available"]
    ),
    "Availability Boolean integrity"
)

test(
    quotations["Pickup_ETA_Minutes"].notna().eq(
        quotations["Is_Available"]
    ).all(),
    "Conditional ETA completeness"
)

test(
    quotations["Pickup_ETA_Minutes"]
    .dropna().gt(0).all(),
    "Positive available pickup ETA"
)

fare_minimum = quotations["Platform"].map(
    minimum_fares
)

test(
    quotations["Quoted_Fare"].ge(
        fare_minimum - 0.005
    ).all(),
    "Minimum fare enforcement"
)

expected_fares = np.round(

    np.maximum(

        fare_minimum.to_numpy(dtype=float),

        (
            quotations["Base_Fare"] +
            quotations["Distance_Charge"] +
            quotations["Duration_Charge"]
        ).to_numpy(dtype=float) *

        quotations["Surge_Multiplier"].to_numpy() *

        quotations["Price_Variation"].to_numpy()

    ),

    2

)

test(
    np.allclose(
        quotations["Quoted_Fare"],
        expected_fares,
        rtol=0,
        atol=1e-10
    ),
    "Fare calculation reconciliation"
)

test(
    quotations["Surge_Multiplier"].ge(1).all(),
    "Minimum surge multiplier"
)

test(
    quotations.loc[
        quotations["Platform"].eq("Informal_Ride"),
        "Surge_Multiplier"
    ].eq(1).all(),
    "Informal ride surge exclusion"
)

for platform in PLATFORMS:

    prefix = platform_prefixes[platform]

    subset = quotations[
        quotations["Platform"].eq(platform)
    ]

    if platform == "Informal_Ride":

        lower, upper = informal_pricing["variation"]

    else:

        lower, upper = pricing[prefix]["variation"]

        test(
            subset["Surge_Multiplier"].le(
                pricing[prefix]["maximum_surge"]
            ).all(),
            f"{platform} surge ceiling"
        )

    test(
        subset["Price_Variation"]
        .between(lower, upper).all(),
        f"{platform} price variation boundaries"
    )

    test(
        subset["Pickup_ETA_Minutes"]
        .dropna().ge(
            eta[prefix]["minimum"]
        ).all(),
        f"{platform} minimum pickup ETA"
    )

    observed_pressure = subset["Marketplace_ID"].map(

        marketplace.set_index(
            "Marketplace_ID"
        )["Marketplace_Pressure"]

    ).to_numpy(dtype=float)

    expected_availability = np.clip(

        availability[prefix]["baseline"] /

        np.power(
            observed_pressure,
            availability[prefix]["exponent"]
        ),

        0,

        1

    )

    test(
        np.allclose(
            subset["Availability_Probability"],
            expected_availability,
            rtol=1e-12,
            atol=1e-12
        ),
        f"{platform} availability reconciliation"
    )


print(
    f"\nQuotation validation: "
    f"{test_count}/{test_count} PASS"
)


# ============================================================
# SECTION 8: COMPETITIVE DIAGNOSTICS
# ============================================================

print("\nPlatform quotation summary...")

summary = quotations.groupby("Platform").agg(

    Records=("Quotation_ID", "count"),

    Mean_Fare=("Quoted_Fare", "mean"),

    Median_Fare=("Quoted_Fare", "median"),

    Minimum_Fare=("Quoted_Fare", "min"),

    Maximum_Fare=("Quoted_Fare", "max"),

    Expected_Availability=(
        "Availability_Probability", "mean"
    ),

    Actual_Availability=("Is_Available", "mean"),

    Mean_Pickup_ETA=("Pickup_ETA_Minutes", "mean"),

    Median_Pickup_ETA=("Pickup_ETA_Minutes", "median")

).reindex(PLATFORMS)

print(summary.round(4).to_string())


# Compare licensed platforms only when both are available.

fare_comparison = quotations.pivot(

    index="Opportunity_ID",

    columns="Platform",

    values="Quoted_Fare"

)

availability_comparison = quotations.pivot(

    index="Opportunity_ID",

    columns="Platform",

    values="Is_Available"

)

eta_comparison = quotations.pivot(

    index="Opportunity_ID",

    columns="Platform",

    values="Pickup_ETA_Minutes"

)

both_available = (

    availability_comparison["Grab"] &

    availability_comparison["Licensed_Competitor"]

)

eligible_fares = fare_comparison.loc[both_available]

grab_cheaper = (

    eligible_fares["Grab"] <

    eligible_fares["Licensed_Competitor"]

)

competitor_cheaper = (

    eligible_fares["Licensed_Competitor"] <

    eligible_fares["Grab"]

)

equal_fares = (

    eligible_fares["Grab"] ==

    eligible_fares["Licensed_Competitor"]

)

eligible_eta = eta_comparison.loc[both_available]

grab_faster = (

    eligible_eta["Grab"] <

    eligible_eta["Licensed_Competitor"]

)

competitor_faster = (

    eligible_eta["Licensed_Competitor"] <

    eligible_eta["Grab"]

)

equal_eta = (

    eligible_eta["Grab"] ==

    eligible_eta["Licensed_Competitor"]

)


print("\nLicensed platform competitive comparison:")

print(f"Both available: {both_available.sum():,}")

print(f"Grab cheaper: {grab_cheaper.sum():,}")

print(
    f"Competitor cheaper: "
    f"{competitor_cheaper.sum():,}"
)

print(f"Equal fares: {equal_fares.sum():,}")

print(f"Grab faster: {grab_faster.sum():,}")

print(f"Competitor faster: {competitor_faster.sum():,}")

print(f"Equal pickup ETA: {equal_eta.sum():,}")


print("\nPrice and waiting time trade-offs:")

print(
    f"Grab more expensive but faster: "
    f"{(competitor_cheaper & grab_faster).sum():,}"
)

print(
    f"Grab cheaper but slower: "
    f"{(grab_cheaper & competitor_faster).sum():,}"
)

print(
    f"Grab cheaper and faster: "
    f"{(grab_cheaper & grab_faster).sum():,}"
)

print(
    f"Competitor cheaper and faster: "
    f"{(competitor_cheaper & competitor_faster).sum():,}"
)


print("\nAvailability coverage:")

available_counts = availability_comparison.sum(axis=1)

for count in range(4):

    print(

        f"{count} available alternatives: "

        f"{available_counts.eq(count).sum():,}"

    )


print("\nDataset summary:")

print(f"Records: {len(quotations):,}")

print(f"Columns: {len(quotations.columns)}")

print(f"Data cells: {quotations.size:,}")

print(
    f"Unavailable alternatives: "
    f"{(~quotations['Is_Available']).sum():,}"
)

print(
    f"Permitted blank ETAs: "
    f"{quotations['Pickup_ETA_Minutes'].isna().sum():,}"
)

print("\nQuotation preview:")

print(
    quotations.head(9)
    .round(4)
    .to_string(index=False)
)


# ============================================================
# SECTION 9: BACKUP AND EXCEL EXPORT
# ============================================================

print("\nPreparing Excel export...")

backup_dir = PROJECT_DIR / "Backups"

backup_dir.mkdir(
    parents=True,
    exist_ok=True
)

timestamp = datetime.now().strftime(
    "%Y%m%d_%H%M%S_%f"
)

backup_path = backup_dir / (

    f"{WORKBOOK_PATH.stem}_{timestamp}.xlsx"

)

temp_path = PROJECT_DIR / (

    f"{WORKBOOK_PATH.stem}_{timestamp}_temp.xlsx"

)

shutil.copy2(
    WORKBOOK_PATH,
    backup_path
)

require(
    backup_path.exists(),
    "Backup creation failed."
)

print(f"Backup created: {backup_path.name}")

export_workbook = load_workbook(WORKBOOK_PATH)

try:

    require(
        OUTPUT_SHEET in export_workbook.sheetnames,
        "Quotation worksheet not found."
    )

    original_formulas = formula_snapshot(
        export_workbook
    )

    worksheet = export_workbook[OUTPUT_SHEET]


    # Clear dedicated quotation output worksheet.

    for table_name in list(worksheet.tables.keys()):

        del worksheet.tables[table_name]

    worksheet.delete_rows(
        1,
        worksheet.max_row
    )


    # Convert legitimate missing ETAs to Excel blanks.

    export_data = quotations.astype(object).where(

        quotations.notna(),

        None

    )

    worksheet.append(OUTPUT_COLUMNS)

    for record in export_data.itertuples(

        index=False,

        name=None

    ):

        worksheet.append(record)


    last_row = len(quotations) + 1

    last_column = get_column_letter(
        len(OUTPUT_COLUMNS)
    )

    table_range = f"A1:{last_column}{last_row}"

    quotation_table = Table(

        displayName=OUTPUT_TABLE,

        ref=table_range

    )

    quotation_table.tableStyleInfo = TableStyleInfo(

        name="TableStyleMedium2",

        showFirstColumn=False,

        showLastColumn=False,

        showRowStripes=True,

        showColumnStripes=False

    )

    worksheet.add_table(quotation_table)

    worksheet.freeze_panes = "D2"

    worksheet.row_dimensions[1].height = 25

    for cell in worksheet[1]:

        cell.alignment = Alignment(

            horizontal="center",

            vertical="center"

        )

    for index, name in enumerate(

        OUTPUT_COLUMNS,

        start=1

    ):

        worksheet.column_dimensions[
            get_column_letter(index)
        ].width = max(len(name) + 3, 18)


    for row in worksheet.iter_rows(

        min_row=2,

        max_row=last_row

    ):

        for index in [4, 5, 6, 9]:

            row[index].number_format = "0.00"

        for index in [7, 8, 10]:

            row[index].number_format = "0.0000"

        row[12].number_format = "0"


    print(f"Records written: {len(quotations):,}")

    print(f"Table range: {table_range}")

    print("Saving temporary workbook...")

    export_workbook.save(temp_path)

finally:

    export_workbook.close()


print("Temporary workbook creation: PASS")


# ============================================================
# SECTION 10: VERIFY TEMPORARY WORKBOOK
# ============================================================

print("\nVerifying exported workbook...")

verification_workbook = load_workbook(

    temp_path,

    data_only=True

)

try:

    worksheet = verification_workbook[OUTPUT_SHEET]

    require(
        OUTPUT_TABLE in worksheet.tables,
        "Exported quotation table not found."
    )

    require(
        worksheet.tables[OUTPUT_TABLE].ref
        == table_range,
        "Exported table range mismatch."
    )

    exported = read_excel_table(

        verification_workbook,

        OUTPUT_SHEET,

        OUTPUT_TABLE

    )

    require(
        exported.columns.tolist() == OUTPUT_COLUMNS,
        "Exported quotation schema mismatch."
    )

    require(
        len(exported) == expected_records,
        "Exported quotation count mismatch."
    )

    exact_columns = [

        "Quotation_ID",
        "Opportunity_ID",
        "Marketplace_ID",
        "Platform",
        "Is_Available"

    ]

    pd.testing.assert_frame_equal(

        exported[exact_columns],

        quotations[exact_columns],

        check_dtype=False,

        check_exact=True

    )

    np.testing.assert_allclose(

        exported[numeric_columns].to_numpy(dtype=float),

        quotations[numeric_columns].to_numpy(dtype=float),

        rtol=1e-12,

        atol=1e-12,

        equal_nan=False

    )

    pd.testing.assert_series_equal(

        exported["Pickup_ETA_Minutes"].astype("Int64"),

        quotations["Pickup_ETA_Minutes"].astype("Int64"),

        check_exact=True

    )

    print("Full quotation dataset verification: PASS")


    for sheet_name, table_name in UPSTREAM_TABLES:

        snapshot = snapshots[(sheet_name, table_name)]

        require(

            verification_workbook[
                sheet_name
            ].tables[table_name].ref == snapshot["range"],

            f"Upstream table range changed: {table_name}"

        )

        current_data = read_excel_table(

            verification_workbook,

            sheet_name,

            table_name

        )

        pd.testing.assert_frame_equal(

            current_data,

            snapshot["data"],

            check_dtype=False,

            check_exact=True

        )

        print(f"{table_name} preservation: PASS")

finally:

    verification_workbook.close()


# Verify upstream formula expressions separately.

formula_workbook = load_workbook(

    temp_path,

    data_only=False

)

try:

    exported_formulas = formula_snapshot(
        formula_workbook
    )

    require(
        original_formulas == exported_formulas,
        "Upstream formula expressions changed."
    )

finally:

    formula_workbook.close()


print("Upstream formula preservation: PASS")

print(
    f"Formula expressions verified: "
    f"{len(original_formulas):,}"
)

print("All export verification tests: PASS")


# ============================================================
# SECTION 11: FINALISE EXPORT
# ============================================================

require(
    temp_path.exists(),
    "Verified temporary workbook not found."
)

require(
    backup_path.exists(),
    "Backup workbook not found."
)

temp_path.replace(WORKBOOK_PATH)

print("\nOriginal workbook replacement: PASS")

print("\nPlatform quotation export completed successfully.")

print(f"Workbook: {WORKBOOK_PATH.name}")

print(f"Worksheet: {OUTPUT_SHEET}")

print(f"Table: {OUTPUT_TABLE}")

print(f"Table range: {table_range}")

print(f"Records: {len(quotations):,}")

print(f"Columns: {len(quotations.columns)}")

print(f"Backup retained: {backup_path.name}")

# ============================================================
# END OF MODULE
# ============================================================
