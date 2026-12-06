
from pathlib import Path

import pandas as pd
import numpy as np

from openpyxl import load_workbook


import shutil

from datetime import datetime

from openpyxl.worksheet.table import (
    Table,
    TableStyleInfo
)

from openpyxl.utils import get_column_letter

from openpyxl.styles import Alignment



PROJECT_DIR = Path(__file__).resolve().parent

WORKBOOK_PATH = (
    PROJECT_DIR
    / "Competitive_Customer_Engagement_Model_v1.xlsx"
)


ASSUMPTIONS_SHEET = "01_Assumptions"
ASSUMPTIONS_TABLE = "tblAssumptions"

LOCATIONS_SHEET = "04_Locations"
LOCATIONS_TABLE = "tblLocations"

OPPORTUNITIES_SHEET = "03_Ride_Opportunities"
OPPORTUNITIES_TABLE = "tblRideOpportunities"

MARKETPLACE_SHEET = "07_Marketplace_Conditions"
MARKETPLACE_TABLE = "tblMarketplaceConditions"


if not WORKBOOK_PATH.exists():

    raise FileNotFoundError(
        f"Workbook not found: {WORKBOOK_PATH}"
    )


print("Workbook located successfully.")


def read_excel_table(
    workbook,
    sheet_name,
    table_name
):

    worksheet = workbook[sheet_name]

    table = worksheet.tables[table_name]

    table_range = worksheet[table.ref]

    records = [
        [cell.value for cell in row]
        for row in table_range
    ]

    return pd.DataFrame(
        records[1:],
        columns=records[0]
    )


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

    locations = read_excel_table(
        workbook,
        LOCATIONS_SHEET,
        LOCATIONS_TABLE
    )

    ride_opportunities = read_excel_table(
        workbook,
        OPPORTUNITIES_SHEET,
        OPPORTUNITIES_TABLE
    )


finally:

    workbook.close()


print("\nMarketplace inputs retrieved.")

print(f"Assumptions: {len(assumptions_df):,}")

print(f"Locations: {len(locations):,}")

print(
    f"Ride opportunities: "
    f"{len(ride_opportunities):,}"
)


print("\nValidating simulation parameters...")


if assumptions_df["Parameter"].duplicated().any():

    raise ValueError(
        "Duplicate assumption parameters."
    )


if assumptions_df["Parameter_ID"].duplicated().any():

    raise ValueError(
        "Duplicate assumption parameter IDs."
    )


assumptions = dict(
    zip(
        assumptions_df["Parameter"],
        assumptions_df["Value"]
    )
)


def get_integer_parameter(
    parameter_name,
    minimum=0
):

    value = float(
        assumptions[parameter_name]
    )

    if (
        not np.isfinite(value)
        or not value.is_integer()
        or value < minimum
    ):

        raise ValueError(
            f"Invalid integer parameter: "
            f"{parameter_name}"
        )

    return int(value)


observation_days = get_integer_parameter(
    "Observation_Days",
    minimum=1
)


random_seed = get_integer_parameter(
    "Marketplace_Random_Seed"
)


start_date = pd.Timestamp(
    assumptions["Simulation_Start_Date"]
)


if pd.isna(start_date):

    raise ValueError(
        "Invalid simulation start date."
    )


start_date = start_date.normalize()


end_date = start_date + pd.Timedelta(
    days=observation_days - 1
)


print(f"Observation days: {observation_days}")

print(f"Random seed: {random_seed}")

print(f"Start date: {start_date.date()}")

print(f"End date: {end_date.date()}")

print("Simulation parameter validation: PASS")


print("\nRetrieving marketplace assumptions...")


time_periods = [
    "Early_Morning",
    "Morning_Peak",
    "Midday",
    "Evening_Peak",
    "Night"
]


def get_positive_parameter(
    parameter_name
):

    value = float(
        assumptions[parameter_name]
    )

    if (
        not np.isfinite(value)
        or value <= 0
    ):

        raise ValueError(
            f"Invalid positive parameter: "
            f"{parameter_name}"
        )

    return value


baseline_demand = {}

baseline_supply = {}


for period in time_periods:

    baseline_demand[period] = (
        get_positive_parameter(
            f"{period}_Demand_Index"
        )
    )

    baseline_supply[period] = (
        get_positive_parameter(
            f"{period}_Supply_Index"
        )
    )


demand_variation_min = get_positive_parameter(
    "Demand_Variation_Min"
)

demand_variation_max = get_positive_parameter(
    "Demand_Variation_Max"
)

supply_variation_min = get_positive_parameter(
    "Supply_Variation_Min"
)

supply_variation_max = get_positive_parameter(
    "Supply_Variation_Max"
)


if not (
    demand_variation_min
    <= 1
    <= demand_variation_max
):

    raise ValueError(
        "Demand variation must contain "
        "the baseline multiplier of 1."
    )


if not (
    supply_variation_min
    <= 1
    <= supply_variation_max
):

    raise ValueError(
        "Supply variation must contain "
        "the baseline multiplier of 1."
    )


print("Marketplace parameter validation: PASS")


print("\nBaseline marketplace conditions:")


baseline_conditions = pd.DataFrame({

    "Time_Period": time_periods,

    "Demand_Index": [
        baseline_demand[period]
        for period in time_periods
    ],

    "Supply_Index": [
        baseline_supply[period]
        for period in time_periods
    ]

})


baseline_conditions["Baseline_Pressure"] = (

    baseline_conditions["Demand_Index"]

    / baseline_conditions["Supply_Index"]

)


baseline_conditions["Minimum_Pressure"] = (

    baseline_conditions["Demand_Index"]
    * demand_variation_min

    / (
        baseline_conditions["Supply_Index"]
        * supply_variation_max
    )

)


baseline_conditions["Maximum_Pressure"] = (

    baseline_conditions["Demand_Index"]
    * demand_variation_max

    / (
        baseline_conditions["Supply_Index"]
        * supply_variation_min
    )

)


print(
    baseline_conditions.round(3)
    .to_string(index=False)
)


print("\nValidating marketplace integration inputs...")


if locations.empty:

    raise ValueError(
        "Location dataset is empty."
    )


if locations["Location_ID"].isna().any():

    raise ValueError(
        "Missing location IDs."
    )


if not locations["Location_ID"].is_unique:

    raise ValueError(
        "Duplicate location IDs."
    )


if locations["Region"].isna().any():

    raise ValueError(
        "Missing geographical regions."
    )


regions = sorted(
    locations["Region"].unique().tolist()
)


print(f"Geographical regions: {len(regions)}")

print(", ".join(regions))


if ride_opportunities.empty:

    raise ValueError(
        "Ride opportunity dataset is empty."
    )


if ride_opportunities["Opportunity_ID"].isna().any():

    raise ValueError(
        "Missing opportunity IDs."
    )


if not ride_opportunities[
    "Opportunity_ID"
].is_unique:

    raise ValueError(
        "Duplicate opportunity IDs."
    )


if not ride_opportunities[
    "Pickup_Location_ID"
].isin(
    locations["Location_ID"]
).all():

    raise ValueError(
        "Invalid pickup location references."
    )


region_lookup = locations.set_index(
    "Location_ID"
)["Region"]


ride_opportunities["Pickup_Region"] = (
    ride_opportunities["Pickup_Location_ID"]
    .map(region_lookup)
)


if ride_opportunities[
    "Pickup_Region"
].isna().any():

    raise ValueError(
        "Unmapped pickup regions."
    )


print("Pickup region mapping: PASS")


ride_opportunities["Journey_Date"] = (
    pd.to_datetime(
        ride_opportunities["Journey_Date"],
        errors="raise"
    )
)


if not ride_opportunities[
    "Journey_Date"
].between(
    start_date,
    end_date
).all():

    raise ValueError(
        "Journey date outside marketplace "
        "observation period."
    )


print("Journey date coverage: PASS")


departure_hours = pd.to_numeric(
    ride_opportunities["Departure_Hour"],
    errors="raise"
).to_numpy(dtype=float)


if (
    not np.isfinite(departure_hours).all()
    or (departure_hours < 0).any()
    or (departure_hours > 23).any()
    or (
        departure_hours
        != np.floor(departure_hours)
    ).any()
):

    raise ValueError(
        "Invalid journey departure hours."
    )


print("Departure hour validation: PASS")


print("Marketplace integration inputs: PASS")


print("\nMarketplace dimension summary...")


hours_per_day = 24


expected_marketplace_records = (

    len(regions)

    * observation_days

    * hours_per_day

)


print(f"Regions: {len(regions)}")

print(f"Observation days: {observation_days}")

print(f"Hours per day: {hours_per_day}")

print(
    f"Expected marketplace records: "
    f"{expected_marketplace_records:,}"
)


print("\nRide opportunities by pickup region:")


print(
    ride_opportunities["Pickup_Region"]
    .value_counts()
    .to_string()
)


print(
    "\nMarketplace input preparation "
    "completed successfully."
)


print("Workbook remains unchanged.")


print("\nGenerating marketplace grid...")


rng = np.random.default_rng(random_seed)


simulation_dates = pd.date_range(
    start=start_date,
    periods=observation_days,
    freq="D"
)


marketplace = pd.MultiIndex.from_product(

    [
        simulation_dates,
        regions,
        range(hours_per_day)
    ],

    names=[
        "Marketplace_Date",
        "Region",
        "Hour"
    ]

).to_frame(index=False)


if len(marketplace) != expected_marketplace_records:

    raise ValueError(
        "Marketplace record count mismatch."
    )


print(
    f"Marketplace records generated: "
    f"{len(marketplace):,}"
)


print("Marketplace grid generation: PASS")


print("\nGenerating marketplace identifiers...")


marketplace["Marketplace_ID"] = [

    f"MC{i:06d}"

    for i in range(
        1,
        len(marketplace) + 1
    )

]


marketplace["Simulation_Day"] = (

    marketplace["Marketplace_Date"]
    - start_date

).dt.days + 1


if not marketplace["Marketplace_ID"].is_unique:

    raise ValueError(
        "Duplicate marketplace IDs."
    )


marketplace_key_columns = [

    "Marketplace_Date",

    "Region",

    "Hour"

]


if marketplace.duplicated(
    subset=marketplace_key_columns
).any():

    raise ValueError(
        "Duplicate marketplace natural keys."
    )


print("Marketplace ID validation: PASS")

print("Marketplace natural key validation: PASS")


print(
    f"First marketplace ID: "
    f"{marketplace['Marketplace_ID'].iloc[0]}"
)


print(
    f"Last marketplace ID: "
    f"{marketplace['Marketplace_ID'].iloc[-1]}"
)


print("\nAssigning marketplace time periods...")


hour_boundaries = {

    "Early_Morning": (0, 6),

    "Morning_Peak": (6, 10),

    "Midday": (10, 17),

    "Evening_Peak": (17, 21),

    "Night": (21, 24)

}


marketplace["Time_Period"] = pd.Series(

    None,

    index=marketplace.index,

    dtype=object

)


for period, (
    start_hour,
    end_hour
) in hour_boundaries.items():

    mask = marketplace["Hour"].between(
        start_hour,
        end_hour - 1
    )


    marketplace.loc[
        mask,
        "Time_Period"
    ] = period


if marketplace["Time_Period"].isna().any():

    raise ValueError(
        "Unassigned marketplace time periods."
    )


print("Marketplace time period assignment: PASS")


print(
    marketplace["Time_Period"]
    .value_counts()
    .reindex(time_periods)
    .to_string()
)


print("\nAssigning baseline marketplace indices...")


marketplace["Baseline_Demand_Index"] = (

    marketplace["Time_Period"]
    .map(baseline_demand)

)


marketplace["Baseline_Supply_Index"] = (

    marketplace["Time_Period"]
    .map(baseline_supply)

)


baseline_columns = [

    "Baseline_Demand_Index",

    "Baseline_Supply_Index"

]


if marketplace[
    baseline_columns
].isna().any().any():

    raise ValueError(
        "Missing baseline marketplace indices."
    )


print("Baseline index assignment: PASS")


print("\nGenerating marketplace variation...")


marketplace["Demand_Variation"] = rng.uniform(

    low=demand_variation_min,

    high=demand_variation_max,

    size=len(marketplace)

)


marketplace["Supply_Variation"] = rng.uniform(

    low=supply_variation_min,

    high=supply_variation_max,

    size=len(marketplace)

)


print("Demand variation generated.")

print("Supply variation generated.")


print("\nCalculating marketplace conditions...")


marketplace["Demand_Index"] = (

    marketplace["Baseline_Demand_Index"]

    * marketplace["Demand_Variation"]

)


marketplace["Supply_Index"] = (

    marketplace["Baseline_Supply_Index"]

    * marketplace["Supply_Variation"]

)


marketplace["Marketplace_Pressure"] = (

    marketplace["Demand_Index"]

    / marketplace["Supply_Index"]

)


print("Marketplace pressure calculation completed.")


print("\nValidating marketplace conditions...")


# Test 1: Record count

if len(marketplace) != expected_marketplace_records:

    raise ValueError(
        "Marketplace record count mismatch."
    )


print("01 - Record count: PASS")


# Test 2: Data completeness

if marketplace.isna().any().any():

    raise ValueError(
        "Missing marketplace values."
    )


print("02 - Data completeness: PASS")


# Test 3: Primary key integrity

if not marketplace["Marketplace_ID"].is_unique:

    raise ValueError(
        "Duplicate marketplace IDs."
    )


print("03 - Primary key integrity: PASS")


# Test 4: Natural key integrity

if marketplace.duplicated(
    subset=marketplace_key_columns
).any():

    raise ValueError(
        "Duplicate marketplace natural keys."
    )


print("04 - Natural key integrity: PASS")


# Test 5: Daily regional coverage

daily_region_counts = marketplace.groupby(

    [
        "Marketplace_Date",
        "Region"
    ]

).size()


if (
    len(daily_region_counts)
    != observation_days * len(regions)

    or not daily_region_counts.eq(
        hours_per_day
    ).all()
):

    raise ValueError(
        "Incomplete daily regional coverage."
    )


print("05 - Daily regional coverage: PASS")


# Test 6: Demand variation boundaries

if not marketplace["Demand_Variation"].between(

    demand_variation_min,

    demand_variation_max

).all():

    raise ValueError(
        "Demand variation outside boundaries."
    )


print("06 - Demand variation boundaries: PASS")


# Test 7: Supply variation boundaries

if not marketplace["Supply_Variation"].between(

    supply_variation_min,

    supply_variation_max

).all():

    raise ValueError(
        "Supply variation outside boundaries."
    )


print("07 - Supply variation boundaries: PASS")


# Test 8: Numerical integrity

numerical_columns = [

    "Baseline_Demand_Index",

    "Baseline_Supply_Index",

    "Demand_Variation",

    "Supply_Variation",

    "Demand_Index",

    "Supply_Index",

    "Marketplace_Pressure"

]


numerical_values = marketplace[
    numerical_columns
].to_numpy(dtype=float)


if (

    not np.isfinite(numerical_values).all()

    or (numerical_values <= 0).any()

):

    raise ValueError(
        "Invalid marketplace numerical values."
    )


print("08 - Numerical integrity: PASS")


# Test 9: Demand calculation

np.testing.assert_allclose(

    marketplace["Demand_Index"],

    marketplace["Baseline_Demand_Index"]
    * marketplace["Demand_Variation"],

    rtol=1e-10,

    atol=1e-12

)


print("09 - Demand calculation: PASS")


# Test 10: Supply calculation

np.testing.assert_allclose(

    marketplace["Supply_Index"],

    marketplace["Baseline_Supply_Index"]
    * marketplace["Supply_Variation"],

    rtol=1e-10,

    atol=1e-12

)


print("10 - Supply calculation: PASS")


# Test 11: Pressure calculation

np.testing.assert_allclose(

    marketplace["Marketplace_Pressure"],

    marketplace["Demand_Index"]
    / marketplace["Supply_Index"],

    rtol=1e-10,

    atol=1e-12

)


print("11 - Pressure calculation: PASS")


# Test 12: Theoretical pressure boundaries

pressure_bounds = baseline_conditions.set_index(
    "Time_Period"
)


minimum_pressure = marketplace[
    "Time_Period"
].map(
    pressure_bounds["Minimum_Pressure"]
)


maximum_pressure = marketplace[
    "Time_Period"
].map(
    pressure_bounds["Maximum_Pressure"]
)


if (

    (
        marketplace["Marketplace_Pressure"]
        < minimum_pressure - 1e-10
    ).any()

    or

    (
        marketplace["Marketplace_Pressure"]
        > maximum_pressure + 1e-10
    ).any()

):

    raise ValueError(
        "Pressure outside theoretical boundaries."
    )


print("12 - Theoretical pressure boundaries: PASS")


print("\nMarketplace calculation validation: 12/12 PASS")


print("\nTesting ride opportunity integration...")


marketplace_reference = marketplace[

    [
        "Marketplace_ID",

        "Marketplace_Date",

        "Region",

        "Hour",

        "Time_Period",

        "Marketplace_Pressure"
    ]

].rename(

    columns={

        "Marketplace_Date": "Journey_Date",

        "Region": "Pickup_Region",

        "Hour": "Departure_Hour",

        "Time_Period": "Marketplace_Time_Period"

    }

)


integration_keys = [

    "Journey_Date",

    "Pickup_Region",

    "Departure_Hour"

]


integrated_opportunities = ride_opportunities.merge(

    marketplace_reference,

    on=integration_keys,

    how="left",

    validate="many_to_one",

    indicator=True

)


if len(integrated_opportunities) != len(
    ride_opportunities
):

    raise ValueError(
        "Integration changed opportunity count."
    )


print("01 - Opportunity count preservation: PASS")


if not integrated_opportunities[
    "_merge"
].eq("both").all():

    raise ValueError(
        "Unmatched marketplace conditions."
    )


print("02 - Marketplace coverage: PASS")


if integrated_opportunities[
    "Marketplace_ID"
].isna().any():

    raise ValueError(
        "Missing marketplace references."
    )


print("03 - Marketplace reference integrity: PASS")


if not integrated_opportunities[
    "Time_Period"
].eq(

    integrated_opportunities[
        "Marketplace_Time_Period"
    ]

).all():

    raise ValueError(
        "Marketplace time period mismatch."
    )


print("04 - Time period consistency: PASS")


if not integrated_opportunities[
    "Opportunity_ID"
].is_unique:

    raise ValueError(
        "Duplicate opportunities after integration."
    )


print("05 - Opportunity primary key preservation: PASS")


print("\nMarketplace integration validation: 5/5 PASS")


print(
    f"Matched ride opportunities: "
    f"{len(integrated_opportunities):,}"
)


print(
    f"Marketplace conditions encountered: "
    f"{integrated_opportunities['Marketplace_ID'].nunique():,}"
)


print(
    f"Marketplace coverage: "
    f"{integrated_opportunities['_merge'].eq('both').mean():.2%}"
)


print("\nMarketplace pressure statistics:")


print(

    marketplace["Marketplace_Pressure"]

    .describe()

    .round(4)

    .to_string()

)


print("\nMarketplace statistics by time period:")


period_statistics = marketplace.groupby(
    "Time_Period"
)[
    [
        "Demand_Index",

        "Supply_Index",

        "Marketplace_Pressure"
    ]
].mean().reindex(time_periods)


print(
    period_statistics.round(4)
    .to_string()
)


print("\nPressure distribution by time period:")


pressure_statistics = marketplace.groupby(
    "Time_Period"
)["Marketplace_Pressure"].agg(

    ["count", "mean", "median", "min", "max"]

).reindex(time_periods)


print(
    pressure_statistics.round(4)
    .to_string()
)


print("\nRandom variation statistics:")


print(

    marketplace[
        [
            "Demand_Variation",

            "Supply_Variation"
        ]
    ]

    .describe()

    .round(4)

    .to_string()

)


print("\nMarketplace pressure categories:")


pressure_categories = pd.cut(

    marketplace["Marketplace_Pressure"],

    bins=[
        0,
        1,
        1.5,
        2,
        np.inf
    ],

    labels=[
        "Balanced_or_Low",

        "Elevated",

        "High",

        "Severe"
    ]

)


pressure_distribution = pressure_categories.value_counts(
    sort=False
)


print(

    pd.DataFrame({

        "Records": pressure_distribution,

        "Percentage": (

            pressure_distribution
            / len(marketplace)
            * 100

        ).round(2)

    }).to_string()

)


print("\nCustomer-experienced marketplace pressure:")


print(

    integrated_opportunities[
        "Marketplace_Pressure"
    ]

    .describe()

    .round(4)

    .to_string()

)


print("\nCustomer-experienced pressure by time period:")


print(

    integrated_opportunities.groupby(
        "Time_Period"
    )["Marketplace_Pressure"]

    .agg(
        ["count", "mean", "median"]
    )

    .reindex(time_periods)

    .round(4)

    .to_string()

)



print("\nMarketplace condition preview:")


print(

    marketplace.head(10)

    .round({

        column: 4

        for column in numerical_columns

    })

    .to_string(index=False)

)


print("\nIntegrated opportunity preview:")


print(

    integrated_opportunities[

        [
            "Opportunity_ID",

            "Journey_Date",

            "Pickup_Region",

            "Departure_Hour",

            "Marketplace_ID",

            "Marketplace_Pressure"
        ]

    ].head(10)

    .round({
        "Marketplace_Pressure": 4
    })

    .to_string(index=False)

)

print("\nMarketplace conditions generated successfully.")

print("Workbook remains unchanged.")


print("\nPreparing final marketplace dataset...")


output_columns = [

    "Marketplace_ID",

    "Simulation_Day",

    "Marketplace_Date",

    "Region",

    "Hour",

    "Time_Period",

    "Baseline_Demand_Index",

    "Baseline_Supply_Index",

    "Demand_Variation",

    "Supply_Variation",

    "Demand_Index",

    "Supply_Index",

    "Marketplace_Pressure"

]


missing_columns = [

    column

    for column in output_columns

    if column not in marketplace.columns

]


if missing_columns:

    raise ValueError(

        f"Missing marketplace output columns: "
        f"{missing_columns}"

    )


marketplace_conditions = (

    marketplace[output_columns]

    .copy()

    .reset_index(drop=True)

)


print("Final marketplace dataset prepared.")


print(
    f"Records: "
    f"{len(marketplace_conditions):,}"
)


print(
    f"Columns: "
    f"{len(marketplace_conditions.columns)}"
)


print(
    f"Data cells: "
    f"{marketplace_conditions.size:,}"
)


print(
    f"Missing values: "
    f"{marketplace_conditions.isna().sum().sum():,}"
)


print("\nFinal dataset data types:")


print(
    marketplace_conditions.dtypes
    .to_string()
)


print("\nValidating final marketplace dataset...")


if marketplace_conditions.columns.tolist() != output_columns:

    raise ValueError(
        "Final marketplace schema mismatch."
    )


print("01 - Output schema: PASS")


if len(marketplace_conditions) != expected_marketplace_records:

    raise ValueError(
        "Final marketplace record count mismatch."
    )


print("02 - Output record count: PASS")


if marketplace_conditions.isna().any().any():

    raise ValueError(
        "Missing final marketplace values."
    )


print("03 - Output completeness: PASS")


if not marketplace_conditions["Marketplace_ID"].is_unique:

    raise ValueError(
        "Duplicate final marketplace IDs."
    )


print("04 - Output primary key integrity: PASS")


if marketplace_conditions.duplicated(

    subset=marketplace_key_columns

).any():

    raise ValueError(
        "Duplicate final marketplace natural keys."
    )


print("05 - Output natural key integrity: PASS")


pd.testing.assert_frame_equal(

    marketplace_conditions,

    marketplace[output_columns]
    .reset_index(drop=True),

    check_exact=True

)


print("06 - Output value preservation: PASS")


print("\nFinal marketplace validation: 6/6 PASS")


print(
    "\nMarketplace dataset ready for Excel export."
)


print("Workbook remains unchanged.")


print("\nCapturing upstream workbook tables...")


upstream_table_references = [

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
     "tblPurposeTimeWeights")

]


upstream_snapshots = {}


snapshot_workbook = load_workbook(

    WORKBOOK_PATH,

    data_only=True

)


try:

    for sheet_name, table_name in (
        upstream_table_references
    ):

        upstream_snapshots[
            (sheet_name, table_name)
        ] = {

            "data": read_excel_table(

                snapshot_workbook,

                sheet_name,

                table_name

            ),

            "range": snapshot_workbook[
                sheet_name
            ].tables[table_name].ref

        }


finally:

    snapshot_workbook.close()


print(
    f"Upstream tables captured: "
    f"{len(upstream_snapshots)}"
)


print("Upstream snapshot creation: PASS")


print("\nPreparing marketplace Excel export...")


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


temp_path = PROJECT_DIR / (

    f"{WORKBOOK_PATH.stem}_{timestamp}_temp.xlsx"

)


shutil.copy2(

    WORKBOOK_PATH,

    backup_path

)


if not backup_path.exists():

    raise RuntimeError(
        "Workbook backup creation failed."
    )


print(f"Backup created: {backup_path.name}")

print("Backup creation: PASS")


print("\nWriting marketplace dataset...")


export_workbook = load_workbook(
    WORKBOOK_PATH
)


try:

    worksheet = export_workbook[
        MARKETPLACE_SHEET
    ]


    # Clear previous marketplace output

    for table_name in list(
        worksheet.tables.keys()
    ):

        del worksheet.tables[table_name]


    worksheet.delete_rows(

        1,

        worksheet.max_row

    )


    # Write column headers

    worksheet.append(output_columns)


    # Write marketplace records

    for record in marketplace_conditions.itertuples(

        index=False,

        name=None

    ):

        worksheet.append(record)


    # Determine table boundaries

    last_column = get_column_letter(
        len(output_columns)
    )


    last_row = len(
        marketplace_conditions
    ) + 1


    table_range = f"A1:{last_column}{last_row}"


    # Create Excel table

    marketplace_table = Table(

        displayName=MARKETPLACE_TABLE,

        ref=table_range

    )


    marketplace_table.tableStyleInfo = (
        TableStyleInfo(

            name="TableStyleMedium2",

            showFirstColumn=False,

            showLastColumn=False,

            showRowStripes=True,

            showColumnStripes=False

        )
    )


    worksheet.add_table(
        marketplace_table
    )


    # Freeze identification columns

    worksheet.freeze_panes = "C2"


    # Format column widths

    for column_number, column_name in enumerate(

        output_columns,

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


    # Format header row

    worksheet.row_dimensions[1].height = 25


    for cell in worksheet[1]:

        cell.alignment = Alignment(

            horizontal="center",

            vertical="center"

        )


    # Format data cells

    for row in worksheet.iter_rows(

        min_row=2,

        max_row=last_row

    ):

        row[1].number_format = "0"

        row[2].number_format = "yyyy-mm-dd"

        row[4].number_format = "0"


        for column_index in range(6, 13):

            row[column_index].number_format = (
                "0.0000"
            )


    print(
        f"Records written: "
        f"{len(marketplace_conditions):,}"
    )


    print(
        f"Excel table created: "
        f"{MARKETPLACE_TABLE}"
    )


    print(f"Table range: {table_range}")


    export_workbook.save(temp_path)


finally:

    export_workbook.close()


print(
    f"Temporary workbook saved: "
    f"{temp_path.name}"
)


print("Temporary workbook creation: PASS")


print("\nVerifying temporary workbook...")


verification_workbook = load_workbook(

    temp_path,

    data_only=True

)


try:

    verification_sheet = verification_workbook[
        MARKETPLACE_SHEET
    ]


    # Test 1: Table existence

    if MARKETPLACE_TABLE not in (
        verification_sheet.tables
    ):

        raise ValueError(
            "Marketplace table not found."
        )


    print("01 - Exported table existence: PASS")


    # Test 2: Table range

    if verification_sheet.tables[
        MARKETPLACE_TABLE
    ].ref != table_range:

        raise ValueError(
            "Marketplace table range mismatch."
        )


    print("02 - Exported table range: PASS")


    exported_marketplace = read_excel_table(

        verification_workbook,

        MARKETPLACE_SHEET,

        MARKETPLACE_TABLE

    )


    # Test 3: Column headers

    if exported_marketplace.columns.tolist() != (
        output_columns
    ):

        raise ValueError(
            "Exported marketplace schema mismatch."
        )


    print("03 - Exported column headers: PASS")


    # Test 4: Record count

    if len(exported_marketplace) != (
        expected_marketplace_records
    ):

        raise ValueError(
            "Exported marketplace count mismatch."
        )


    print("04 - Exported record count: PASS")


    # Normalise date representations

    expected_export = marketplace_conditions.copy()


    for dataframe in [

        exported_marketplace,

        expected_export

    ]:

        dataframe["Marketplace_Date"] = (

            pd.to_datetime(
                dataframe["Marketplace_Date"]
            )

            .astype("datetime64[us]")

        )


    # Test 5: Exact non-floating-point comparison

    exact_columns = [

        column

        for column in output_columns

        if column not in numerical_columns

    ]


    pd.testing.assert_frame_equal(

        exported_marketplace[
            exact_columns
        ].reset_index(drop=True),

        expected_export[
            exact_columns
        ].reset_index(drop=True),

        check_dtype=False,

        check_exact=True

    )


    print("05 - Exact field comparison: PASS")


    # Test 6: Floating-point comparison

    np.testing.assert_allclose(

        exported_marketplace[
            numerical_columns
        ].to_numpy(dtype=float),

        expected_export[
            numerical_columns
        ].to_numpy(dtype=float),

        rtol=1e-12,

        atol=1e-12,

        equal_nan=False

    )


    print("06 - Numerical field comparison: PASS")


    # Test 7: Exported data completeness

    if exported_marketplace.isna().any().any():

        raise ValueError(
            "Missing exported marketplace values."
        )


    print("07 - Exported data completeness: PASS")


    # Verify all upstream tables

    for test_number, (
        sheet_name,
        table_name
    ) in enumerate(

        upstream_table_references,

        start=8

    ):

        snapshot = upstream_snapshots[
            (sheet_name, table_name)
        ]


        current_range = verification_workbook[
            sheet_name
        ].tables[table_name].ref


        if current_range != snapshot["range"]:

            raise ValueError(

                f"Upstream table range changed: "
                f"{table_name}"

            )


        current_data = read_excel_table(

            verification_workbook,

            sheet_name,

            table_name

        )


        pd.testing.assert_frame_equal(

            current_data.reset_index(drop=True),

            snapshot["data"].reset_index(drop=True),

            check_dtype=False,

            check_exact=True

        )


        print(

            f"{test_number:02d} - "
            f"{table_name} preservation: PASS"

        )


finally:

    verification_workbook.close()


print("\nExport verification: 18/18 PASS")


print("\nFinalising marketplace workbook export...")


if not temp_path.exists():

    raise FileNotFoundError(
        "Verified temporary workbook not found."
    )


if not backup_path.exists():

    raise FileNotFoundError(
        "Backup workbook not found."
    )


temp_path.replace(WORKBOOK_PATH)


print("Original workbook replacement: PASS")


print(
    "\nMarketplace export completed successfully."
)


print(f"Workbook: {WORKBOOK_PATH.name}")

print(f"Worksheet: {MARKETPLACE_SHEET}")

print(f"Table: {MARKETPLACE_TABLE}")

print(f"Table range: {table_range}")


print(
    f"Exported records: "
    f"{len(marketplace_conditions):,}"
)


print(
    f"Exported columns: "
    f"{len(output_columns)}"
)


print(
    f"Backup retained: "
    f"{backup_path.name}"
)

