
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

# Project configuration
PROJECT_DIR = Path(__file__).resolve().parent

WORKBOOK_PATH = PROJECT_DIR / (
    "Competitive_Customer_Engagement_Model_v1.xlsx"
)

ASSUMPTIONS_SHEET = "01_Assumptions"
ASSUMPTIONS_TABLE = "tblAssumptions"

CUSTOMERS_SHEET = "02_Customers"
CUSTOMERS_TABLE = "tblCustomers"

OPPORTUNITIES_SHEET = "03_Ride_Opportunities"
OPPORTUNITIES_TABLE = "tblRideOpportunities"

LOCATIONS_SHEET = "04_Locations"
LOCATIONS_TABLE = "tblLocations"

PROFILES_SHEET = "05_Customer_Travel_Profiles"
PROFILES_TABLE = "tblCustomerTravelProfiles"

RULES_SHEET = "06_Journey_Purpose_Rules"

PURPOSES_TABLE = "tblJourneyPurposes"
PURPOSE_WEIGHTS_TABLE = "tblPurposeWeights"
URGENCY_WEIGHTS_TABLE = "tblUrgencyWeights"
TIME_WEIGHTS_TABLE = "tblPurposeTimeWeights"


if not WORKBOOK_PATH.exists():

    raise FileNotFoundError(
        f"Workbook not found: {WORKBOOK_PATH}"
    )

print("Workbook located successfully.")


# Read a named Excel table
def read_excel_table(
    workbook,
    sheet_name,
    table_name
):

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

    profiles = read_excel_table(
        workbook,
        PROFILES_SHEET,
        PROFILES_TABLE
    )

    purposes = read_excel_table(
        workbook,
        RULES_SHEET,
        PURPOSES_TABLE
    )

    purpose_weights = read_excel_table(
        workbook,
        RULES_SHEET,
        PURPOSE_WEIGHTS_TABLE
    )

    urgency_weights = read_excel_table(
        workbook,
        RULES_SHEET,
        URGENCY_WEIGHTS_TABLE
    )

    time_weights = read_excel_table(
        workbook,
        RULES_SHEET,
        TIME_WEIGHTS_TABLE
    )

finally:

    workbook.close()


print("\nModel inputs retrieved.")

datasets = {
    "Assumptions": assumptions_df,
    "Customers": customers,
    "Locations": locations,
    "Travel profiles": profiles,
    "Journey purposes": purposes,
    "Purpose weights": purpose_weights,
    "Urgency weights": urgency_weights,
    "Temporal weights": time_weights
}

for name, dataframe in datasets.items():

    print(f"{name}: {len(dataframe):,}")


print("\nValidating simulation parameters...")


# Check assumption uniqueness
if assumptions_df["Parameter"].duplicated().any():

    raise ValueError(
        "Duplicate assumption parameters detected."
    )


assumptions = dict(
    zip(
        assumptions_df["Parameter"],
        assumptions_df["Value"]
    )
)


# Validate integer parameters
def get_integer_parameter(
    parameter_name,
    minimum=0
):

    value = float(
        assumptions[parameter_name]
    )

    if (
        not np.isfinite(value)
        or value % 1 != 0
        or value < minimum
    ):

        raise ValueError(
            f"Invalid parameter: {parameter_name}"
        )

    return int(value)


customer_count = get_integer_parameter(
    "Customer_Count",
    minimum=1
)

observation_days = get_integer_parameter(
    "Observation_Days",
    minimum=1
)

random_seed = get_integer_parameter(
    "Opportunity_Random_Seed"
)

baseline_days = get_integer_parameter(
    "Baseline_Days"
)

promotion_days = get_integer_parameter(
    "Promotion_Days"
)

post_promotion_days = get_integer_parameter(
    "Post_Promotion_Days"
)


# Validate experiment duration
if (
    baseline_days
    + promotion_days
    + post_promotion_days
    != observation_days
):

    raise ValueError(
        "Experiment phase durations do not match "
        "the observation period."
    )


# Retrieve simulation start date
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


print(f"Customer count: {customer_count:,}")

print(f"Observation days: {observation_days}")

print(f"Random seed: {random_seed}")

print(f"Start date: {start_date.date()}")

print(f"End date: {end_date.date()}")

print("Simulation parameter validation: PASS")


print("\nValidating customer integration...")


# Validate expected customer counts
if len(customers) != customer_count:

    raise ValueError(
        "Customer dataset count mismatch."
    )

if len(profiles) != customer_count:

    raise ValueError(
        "Travel profile count mismatch."
    )


# Validate customer identifiers
for name, dataframe in [
    ("Customers", customers),
    ("Travel profiles", profiles)
]:

    if dataframe["Customer_ID"].isna().any():

        raise ValueError(
            f"{name}: missing customer IDs."
        )

    if dataframe["Customer_ID"].duplicated().any():

        raise ValueError(
            f"{name}: duplicate customer IDs."
        )


# Validate matching customer populations
if (
    set(customers["Customer_ID"])
    != set(profiles["Customer_ID"])
):

    raise ValueError(
        "Customer and travel profile IDs do not match."
    )


# Integrate customer and travel profile datasets
customer_profiles = customers.merge(
    profiles,
    on="Customer_ID",
    how="inner",
    validate="one_to_one"
)


if len(customer_profiles) != customer_count:

    raise ValueError(
        "Integrated customer count mismatch."
    )


print("Customer ID validation: PASS")

print("Customer referential integrity: PASS")

print("One-to-one customer integration: PASS")

print(
    f"Integrated customer records: "
    f"{len(customer_profiles):,}"
)

print(
    f"Integrated customer columns: "
    f"{len(customer_profiles.columns)}"
)


print("\nCalculating ride opportunity counts...")


# Retrieve customer ride frequencies
frequencies = pd.to_numeric(
    customer_profiles["Monthly_Ride_Frequency"],
    errors="raise"
).to_numpy(dtype=float)


# Validate frequency values
if not np.isfinite(frequencies).all():

    raise ValueError(
        "Non-finite ride frequencies detected."
    )

if (frequencies < 0).any():

    raise ValueError(
        "Negative ride frequencies detected."
    )

if (frequencies % 1 != 0).any():

    raise ValueError(
        "Non-integer ride frequencies detected."
    )


# Calculate opportunities for observation period
customer_profiles["Opportunity_Count"] = (
    np.rint(
        frequencies * observation_days / 30
    ).astype(int)
)


total_opportunities = int(
    customer_profiles["Opportunity_Count"].sum()
)


if total_opportunities <= 0:

    raise ValueError(
        "No ride opportunities to generate."
    )


print("Ride frequency validation: PASS")


print("\nOpportunity count diagnostics:")

print(
    f"Total monthly ride frequency: "
    f"{frequencies.sum():,.0f}"
)

print(
    f"Total ride opportunities: "
    f"{total_opportunities:,}"
)

print(
    f"Mean opportunities per customer: "
    f"{customer_profiles['Opportunity_Count'].mean():.2f}"
)

print(
    f"Minimum opportunities: "
    f"{customer_profiles['Opportunity_Count'].min()}"
)

print(
    f"Maximum opportunities: "
    f"{customer_profiles['Opportunity_Count'].max()}"
)


print("\nCustomer opportunity preview:")

print(
    customer_profiles[
        [
            "Customer_ID",
            "Employment_Status",
            "Monthly_Ride_Frequency",
            "Opportunity_Count"
        ]
    ].head(10).to_string(index=False)
)


print("\nRide opportunity input integration completed.")

print("Workbook remains unchanged.")


# Initialise opportunity random number generator
rng = np.random.default_rng(random_seed)


print("\nGenerating ride opportunity records...")


# Expand customers into individual opportunities
opportunities = (
    customer_profiles.loc[
        customer_profiles.index.repeat(
            customer_profiles["Opportunity_Count"]
        )
    ]
    .reset_index(drop=True)
    .copy()
)


if len(opportunities) != total_opportunities:

    raise ValueError(
        "Generated opportunity count mismatch."
    )


print(
    f"Expanded opportunity records: "
    f"{len(opportunities):,}"
)

print("Opportunity expansion validation: PASS")


# Generate unique opportunity identifiers
opportunities["Opportunity_ID"] = [
    f"RO{i:06d}"
    for i in range(
        1,
        total_opportunities + 1
    )
]


if opportunities["Opportunity_ID"].duplicated().any():

    raise ValueError(
        "Duplicate opportunity IDs detected."
    )


print("Opportunity ID validation: PASS")

print(
    f"First opportunity ID: "
    f"{opportunities['Opportunity_ID'].iloc[0]}"
)

print(
    f"Last opportunity ID: "
    f"{opportunities['Opportunity_ID'].iloc[-1]}"
)


# Generate simulation days
opportunities["Simulation_Day"] = rng.integers(
    low=1,
    high=observation_days + 1,
    size=total_opportunities
)


# Convert simulation days into calendar dates
opportunities["Journey_Date"] = (
    start_date
    + pd.to_timedelta(
        opportunities["Simulation_Day"] - 1,
        unit="D"
    )
)


# Derive day-of-week information
opportunities["Day_Of_Week"] = (
    opportunities["Journey_Date"]
    .dt.day_name()
)


# Identify weekend journeys
opportunities["Is_Weekend"] = (
    opportunities["Journey_Date"]
    .dt.day_of_week >= 5
)


print("Journey dates generated.")


# Define experiment phase boundaries
baseline_end = baseline_days

promotion_end = (
    baseline_days + promotion_days
)


# Assign experiment phases
opportunities["Experiment_Phase"] = np.select(
    [
        opportunities["Simulation_Day"] <= baseline_end,

        opportunities["Simulation_Day"] <= promotion_end
    ],
    [
        "Baseline",
        "Promotion"
    ],
    default="Post_Promotion"
)


print("Experiment phases assigned.")


print("\nValidating generated opportunity records...")


# Validate total record count
if len(opportunities) != total_opportunities:

    raise ValueError(
        "Opportunity record count mismatch."
    )


# Validate customer-level opportunity counts
actual_counts = (
    opportunities.groupby("Customer_ID")
    .size()
)


expected_counts = (
    customer_profiles.set_index("Customer_ID")
    ["Opportunity_Count"]
)


actual_counts = actual_counts.reindex(
    expected_counts.index,
    fill_value=0
)


pd.testing.assert_series_equal(
    actual_counts,
    expected_counts,
    check_names=False,
    check_dtype=False
)


print("Customer opportunity reconciliation: PASS")


# Validate simulation day boundaries
if not opportunities["Simulation_Day"].between(
    1,
    observation_days
).all():

    raise ValueError(
        "Simulation day outside valid range."
    )


print("Simulation day validation: PASS")


# Validate calendar date boundaries
if not opportunities["Journey_Date"].between(
    start_date,
    end_date
).all():

    raise ValueError(
        "Journey date outside observation period."
    )


print("Journey date validation: PASS")


# Validate simulation day and date consistency
calculated_days = (
    opportunities["Journey_Date"] - start_date
).dt.days + 1


if not calculated_days.equals(
    opportunities["Simulation_Day"]
):

    raise ValueError(
        "Simulation day and journey date mismatch."
    )


print("Calendar consistency validation: PASS")


# Validate day-of-week labels
if not opportunities["Day_Of_Week"].equals(
    opportunities["Journey_Date"].dt.day_name()
):

    raise ValueError(
        "Incorrect day-of-week labels."
    )


# Validate weekend classification
expected_weekends = (
    opportunities["Journey_Date"].dt.day_of_week >= 5
)


if not opportunities["Is_Weekend"].equals(
    expected_weekends
):

    raise ValueError(
        "Incorrect weekend classification."
    )


print("Day-of-week validation: PASS")


# Validate experiment phase boundaries
phase_boundaries = {
    "Baseline": (
        1,
        baseline_end
    ),
    "Promotion": (
        baseline_end + 1,
        promotion_end
    ),
    "Post_Promotion": (
        promotion_end + 1,
        observation_days
    )
}


if not opportunities["Experiment_Phase"].isin(
    phase_boundaries.keys()
).all():

    raise ValueError(
        "Invalid experiment phase detected."
    )


for phase, (first_day, last_day) in (
    phase_boundaries.items()
):

    phase_days = opportunities.loc[
        opportunities["Experiment_Phase"] == phase,
        "Simulation_Day"
    ]

    if not phase_days.between(
        first_day,
        last_day
    ).all():

        raise ValueError(
            f"Invalid day assigned to phase: {phase}"
        )


    print(f"{phase} phase validation: PASS")


print("Transactional record validation: PASS")


print("\nOpportunity record preview:")


preview_columns = [
    "Opportunity_ID",
    "Customer_ID",
    "Simulation_Day",
    "Journey_Date",
    "Day_Of_Week",
    "Is_Weekend",
    "Experiment_Phase"
]


print(
    opportunities[preview_columns]
    .head(10)
    .to_string(index=False)
)


print("\nExperiment phase distribution:")


phase_counts = (
    opportunities["Experiment_Phase"]
    .value_counts()
    .reindex(
        [
            "Baseline",
            "Promotion",
            "Post_Promotion"
        ],
        fill_value=0
    )
)


phase_summary = pd.DataFrame({
    "Records": phase_counts,
    "Percentage": (
        phase_counts / total_opportunities * 100
    ).round(2)
})


print(phase_summary.to_string())


print("\nDay-of-week distribution:")


weekday_order = [
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
    "Sunday"
]


day_counts = (
    opportunities["Day_Of_Week"]
    .value_counts()
    .reindex(
        weekday_order,
        fill_value=0
    )
)


print(day_counts.to_string())


print("\nDay-type distribution:")


day_type_counts = (
    opportunities["Is_Weekend"]
    .map({
        True: "Weekend",
        False: "Weekday"
    })
    .value_counts()
)


print(day_type_counts.to_string())


print("\nDaily opportunity volume statistics:")


daily_counts = (
    opportunities.groupby("Journey_Date")
    .size()
    .reindex(
        pd.date_range(
            start_date,
            end_date,
            freq="D"
        ),
        fill_value=0
    )
)


print(
    daily_counts.describe()
    .round(2)
    .to_string()
)


print("\nTransactional foundation summary:")

print(
    f"Unique customers: "
    f"{opportunities['Customer_ID'].nunique():,}"
)

print(
    f"Total opportunities: "
    f"{len(opportunities):,}"
)

print(
    f"Unique opportunity IDs: "
    f"{opportunities['Opportunity_ID'].nunique():,}"
)

print(
    f"First generated journey date: "
    f"{opportunities['Journey_Date'].min().date()}"
)

print(
    f"Last generated journey date: "
    f"{opportunities['Journey_Date'].max().date()}"
)

print(f"Random seed: {random_seed}")


print("\nTransactional foundation generated successfully.")

print("Workbook remains unchanged.")


print("\nPreparing journey probability tables...")


employment_categories = [
    "Employed",
    "Self_Employed",
    "Student",
    "Not_Employed"
]

urgency_categories = [
    "Urgent",
    "Routine",
    "Flexible"
]

time_periods = [
    "Early_Morning",
    "Morning_Peak",
    "Midday",
    "Evening_Peak",
    "Night"
]


purpose_ids = purposes["Purpose_ID"].tolist()


purpose_lookup = (
    purposes.set_index("Purpose_ID")
    ["Journey_Purpose"]
)


purpose_probability_lookup = (
    purpose_weights.set_index("Purpose_ID")
    .reindex(purpose_ids)
)


urgency_probability_lookup = (
    urgency_weights.set_index("Purpose_ID")
)


temporal_weight_lookup = (
    time_weights.set_index(
        ["Purpose_ID", "Day_Type"]
    )
)


print("Journey probability tables prepared.")


# Validate and normalise probability weights
def normalise_weights(weights):

    weights = np.asarray(
        weights,
        dtype=float
    )

    if not np.isfinite(weights).all():

        raise ValueError(
            "Non-finite probability weights."
        )

    if (weights < 0).any():

        raise ValueError(
            "Negative probability weights."
        )

    total = weights.sum()

    if not np.isfinite(total) or total <= 0:

        raise ValueError(
            "Probability weights must have "
            "a positive finite total."
        )

    return weights / total


print("\nGenerating journey purposes...")


# Initialise output column
opportunities["Purpose_ID"] = pd.Series(
    None,
    index=opportunities.index,
    dtype=object
)


# Validate employment categories
if not opportunities["Employment_Status"].isin(
    employment_categories
).all():

    raise ValueError(
        "Invalid employment category detected."
    )


# Generate purposes by employment category
for employment in employment_categories:

    mask = (
        opportunities["Employment_Status"]
        == employment
    )

    group_count = int(mask.sum())

    if group_count == 0:

        continue


    probabilities = normalise_weights(
        purpose_probability_lookup[employment]
        .to_numpy(dtype=float)
    )


    selected_purposes = rng.choice(
        purpose_ids,
        size=group_count,
        p=probabilities
    )


    opportunities.loc[
        mask,
        "Purpose_ID"
    ] = selected_purposes


    print(
        f"{employment}: "
        f"{group_count:,} purposes generated."
    )


# Map purpose IDs to descriptive names
opportunities["Actual_Journey_Purpose"] = (
    opportunities["Purpose_ID"]
    .map(purpose_lookup)
)


print("Journey purpose generation completed.")


print("\nGenerating journey urgency...")


opportunities["Journey_Type"] = pd.Series(
    None,
    index=opportunities.index,
    dtype=object
)


for purpose_id in purpose_ids:

    mask = (
        opportunities["Purpose_ID"]
        == purpose_id
    )

    group_count = int(mask.sum())

    if group_count == 0:

        continue


    probabilities = normalise_weights(
        urgency_probability_lookup.loc[
            purpose_id,
            urgency_categories
        ].to_numpy(dtype=float)
    )


    opportunities.loc[
        mask,
        "Journey_Type"
    ] = rng.choice(
        urgency_categories,
        size=group_count,
        p=probabilities
    )


print("Journey urgency generation completed.")


print("\nGenerating departure time periods...")


# Retrieve baseline temporal probabilities
baseline_probabilities = {}


for day_type in ["Weekday", "Weekend"]:

    baseline_probabilities[day_type] = (
        normalise_weights(
            [
                assumptions[
                    f"{day_type}_{period}"
                ]
                for period in time_periods
            ]
        )
    )


# Initialise output column
opportunities["Time_Period"] = pd.Series(
    None,
    index=opportunities.index,
    dtype=object
)


# Generate time periods by purpose and day type
for purpose_id in purpose_ids:

    for day_type in ["Weekday", "Weekend"]:

        is_weekend = day_type == "Weekend"


        mask = (
            (
                opportunities["Purpose_ID"]
                == purpose_id
            )
            &
            (
                opportunities["Is_Weekend"]
                == is_weekend
            )
        )


        group_count = int(mask.sum())

        if group_count == 0:

            continue


        weights = temporal_weight_lookup.loc[
            (purpose_id, day_type),
            time_periods
        ].to_numpy(dtype=float)


        probabilities = normalise_weights(
            baseline_probabilities[day_type]
            * weights
        )


        opportunities.loc[
            mask,
            "Time_Period"
        ] = rng.choice(
            time_periods,
            size=group_count,
            p=probabilities
        )


print("Departure time period generation completed.")


print("\nGenerating departure hours...")


# Define time period hour boundaries
hour_boundaries = {
    "Early_Morning": (0, 6),
    "Morning_Peak": (6, 10),
    "Midday": (10, 17),
    "Evening_Peak": (17, 21),
    "Night": (21, 24)
}


# Initialise departure hours
opportunities["Departure_Hour"] = -1


for period, (start_hour, end_hour) in (
    hour_boundaries.items()
):

    mask = (
        opportunities["Time_Period"]
        == period
    )

    group_count = int(mask.sum())

    if group_count == 0:

        continue


    opportunities.loc[
        mask,
        "Departure_Hour"
    ] = rng.integers(
        low=start_hour,
        high=end_hour,
        size=group_count
    )


print("Departure hour generation completed.")


print("\nValidating generated journey attributes...")


# Validate required journey attributes
journey_columns = [
    "Purpose_ID",
    "Actual_Journey_Purpose",
    "Journey_Type",
    "Time_Period",
    "Departure_Hour"
]


if opportunities[journey_columns].isna().any().any():

    raise ValueError(
        "Missing journey attributes detected."
    )


print("Journey attribute completeness: PASS")


# Validate journey purpose references
if not opportunities["Purpose_ID"].isin(
    purpose_ids
).all():

    raise ValueError(
        "Invalid journey purpose IDs."
    )


expected_purpose_names = (
    opportunities["Purpose_ID"]
    .map(purpose_lookup)
)


if not expected_purpose_names.equals(
    opportunities["Actual_Journey_Purpose"]
):

    raise ValueError(
        "Journey purpose description mismatch."
    )


print("Journey purpose integrity: PASS")


# Validate work journey eligibility
work_journeys = opportunities[
    opportunities["Purpose_ID"].isin(
        ["JP01", "JP02", "JP03"]
    )
]


if not work_journeys["Employment_Status"].isin(
    ["Employed", "Self_Employed"]
).all():

    raise ValueError(
        "Ineligible work-related journeys."
    )


print("Work journey eligibility: PASS")


# Validate education journey eligibility
education_journeys = opportunities[
    opportunities["Purpose_ID"].isin(
        ["JP04", "JP05"]
    )
]


if not education_journeys[
    "Employment_Status"
].eq("Student").all():

    raise ValueError(
        "Ineligible education-related journeys."
    )


print("Education journey eligibility: PASS")


# Validate urgency categories
if not opportunities["Journey_Type"].isin(
    urgency_categories
).all():

    raise ValueError(
        "Invalid journey urgency category."
    )


print("Journey urgency validation: PASS")


# Validate time period categories
if not opportunities["Time_Period"].isin(
    time_periods
).all():

    raise ValueError(
        "Invalid departure time period."
    )


print("Time period validation: PASS")


# Validate departure hour range
if not opportunities["Departure_Hour"].between(
    0,
    23
).all():

    raise ValueError(
        "Departure hour outside valid range."
    )


print("Departure hour range validation: PASS")


# Validate time period and hour consistency
for period, (start_hour, end_hour) in (
    hour_boundaries.items()
):

    hours = opportunities.loc[
        opportunities["Time_Period"] == period,
        "Departure_Hour"
    ]


    if not hours.between(
        start_hour,
        end_hour - 1
    ).all():

        raise ValueError(
            f"Departure hour mismatch: {period}"
        )


print("Time period and hour consistency: PASS")


# Confirm record count remains unchanged
if len(opportunities) != total_opportunities:

    raise ValueError(
        "Opportunity count changed unexpectedly."
    )


print("Opportunity count preservation: PASS")

print("Journey attribute validation: PASS")


print("\nJourney purpose distribution:")


purpose_counts = (
    opportunities["Actual_Journey_Purpose"]
    .value_counts()
)


purpose_summary = pd.DataFrame({
    "Records": purpose_counts,
    "Percentage": (
        purpose_counts / total_opportunities * 100
    ).round(2)
})


print(purpose_summary.to_string())


print("\nJourney purposes by employment status:")


print(
    pd.crosstab(
        opportunities["Actual_Journey_Purpose"],
        opportunities["Employment_Status"]
    ).to_string()
)


print("\nJourney urgency distribution:")


urgency_counts = (
    opportunities["Journey_Type"]
    .value_counts()
    .reindex(
        urgency_categories,
        fill_value=0
    )
)


urgency_summary = pd.DataFrame({
    "Records": urgency_counts,
    "Percentage": (
        urgency_counts / total_opportunities * 100
    ).round(2)
})


print(urgency_summary.to_string())


print("\nUrgency distribution by journey purpose (%):")


print(
    (
        pd.crosstab(
            opportunities["Actual_Journey_Purpose"],
            opportunities["Journey_Type"],
            normalize="index"
        )
        .reindex(
            columns=urgency_categories,
            fill_value=0
        )
        * 100
    ).round(2).to_string()
)


print("\nDeparture time distribution:")


print(
    opportunities["Time_Period"]
    .value_counts()
    .reindex(
        time_periods,
        fill_value=0
    )
    .to_string()
)


print("\nTime periods by journey purpose (%):")


print(
    (
        pd.crosstab(
            opportunities["Actual_Journey_Purpose"],
            opportunities["Time_Period"],
            normalize="index"
        )
        .reindex(
            columns=time_periods,
            fill_value=0
        )
        * 100
    ).round(2).to_string()
)


print("\nDeparture hour distribution:")


print(
    opportunities["Departure_Hour"]
    .value_counts()
    .sort_index()
    .to_string()
)


print("\nGenerated journey preview:")


preview_columns = [
    "Opportunity_ID",
    "Customer_ID",
    "Journey_Date",
    "Employment_Status",
    "Actual_Journey_Purpose",
    "Journey_Type",
    "Time_Period",
    "Departure_Hour"
]


print(
    opportunities[preview_columns]
    .head(10)
    .to_string(index=False)
)


print(
    f"\nTotal opportunities: "
    f"{len(opportunities):,}"
)


print("\nJourney attributes generated successfully.")

print("Workbook remains unchanged.")


print("\nPreparing geographical lookup tables...")


# Validate location master
if locations.empty:

    raise ValueError(
        "Location master is empty."
    )


if locations["Location_ID"].duplicated().any():

    raise ValueError(
        "Duplicate location IDs detected."
    )


if locations.isna().any().any():

    raise ValueError(
        "Missing location master values."
    )


# Create location lookup
location_lookup = locations.set_index(
    "Location_ID"
)


# Define eligible destination categories
business_location_types = [
    "COM",
    "IND",
    "RET",
    "MED",
    "EDU",
    "FNB",
    "HTL",
    "TRN",
    "AIR",
    "REC"
]


errand_location_types = [
    "COM",
    "RET",
    "TRN",
    "FNB"
]


return_location_types = [
    "COM",
    "IND",
    "RET",
    "MED",
    "EDU",
    "FNB",
    "HTL",
    "TRN",
    "AIR",
    "REC"
]


print("Geographical lookup tables prepared.")


# Select a weighted random location
def select_location(
    eligible_types,
    exclude_id=None
):

    candidates = locations.loc[
        locations["Location_Type"].isin(
            eligible_types
        )
    ]


    if exclude_id is not None:

        candidates = candidates.loc[
            candidates["Location_ID"]
            != exclude_id
        ]


    if candidates.empty:

        raise ValueError(
            f"No eligible locations for: "
            f"{eligible_types}"
        )


    probabilities = normalise_weights(
        candidates["Selection_Weight"]
        .to_numpy(dtype=float)
    )


    return rng.choice(
        candidates["Location_ID"].to_numpy(),
        p=probabilities
    )


print("\nGenerating pickup and drop-off locations...")


pickup_locations = []

dropoff_locations = []


for row in opportunities.itertuples(
    index=False
):

    purpose = row.Purpose_ID

    home = row.Home_Location_ID

    work = row.Work_Location_ID

    education = row.Education_Location_ID


    if purpose == "JP01":

        pickup = home
        dropoff = work


    elif purpose == "JP02":

        pickup = work
        dropoff = home


    elif purpose == "JP03":

        pickup = work

        dropoff = select_location(
            business_location_types,
            exclude_id=pickup
        )


    elif purpose == "JP04":

        pickup = home
        dropoff = education


    elif purpose == "JP05":

        pickup = education
        dropoff = home


    elif purpose == "JP06":

        pickup = home

        dropoff = (
            row.Preferred_Retail_Location_ID
        )


    elif purpose == "JP07":

        pickup = home

        dropoff = (
            row.Preferred_Dining_Location_ID
        )


    elif purpose == "JP08":

        pickup = home

        dropoff = (
            row.Preferred_Recreation_Location_ID
        )


    elif purpose == "JP09":

        pickup = home

        dropoff = select_location(
            ["AIR"]
        )


    elif purpose == "JP10":

        pickup = select_location(
            ["AIR"]
        )

        dropoff = home


    elif purpose == "JP11":

        pickup = home

        dropoff = select_location(
            ["MED"]
        )


    elif purpose == "JP12":

        pickup = home

        dropoff = select_location(
            ["TRN"]
        )


    elif purpose == "JP13":

        pickup = home

        dropoff = select_location(
            errand_location_types
        )


    elif purpose == "JP14":

        pickup = select_location(
            return_location_types
        )

        dropoff = home


    else:

        raise ValueError(
            f"Unknown journey purpose: {purpose}"
        )


    pickup_locations.append(pickup)

    dropoff_locations.append(dropoff)


opportunities["Pickup_Location_ID"] = (
    pickup_locations
)


opportunities["Dropoff_Location_ID"] = (
    dropoff_locations
)


print(
    "Pickup and drop-off generation completed."
)


print("\nValidating geographical assignments...")


# Validate location completeness
location_columns = [
    "Pickup_Location_ID",
    "Dropoff_Location_ID"
]


if opportunities[
    location_columns
].isna().any().any():

    raise ValueError(
        "Missing pickup or drop-off locations."
    )


print("Location completeness: PASS")


# Validate location references
for column in location_columns:

    if not opportunities[column].isin(
        location_lookup.index
    ).all():

        raise ValueError(
            f"Invalid location reference: {column}"
        )


    print(f"{column} integrity: PASS")


# Validate different location identifiers
if (
    opportunities["Pickup_Location_ID"]
    == opportunities["Dropoff_Location_ID"]
).any():

    raise ValueError(
        "Identical pickup and drop-off IDs detected."
    )


print("Pickup and drop-off distinction: PASS")


# Validate persistent location rules
persistent_rules = {
    "JP01": (
        "Home_Location_ID",
        "Work_Location_ID"
    ),
    "JP02": (
        "Work_Location_ID",
        "Home_Location_ID"
    ),
    "JP04": (
        "Home_Location_ID",
        "Education_Location_ID"
    ),
    "JP05": (
        "Education_Location_ID",
        "Home_Location_ID"
    ),
    "JP06": (
        "Home_Location_ID",
        "Preferred_Retail_Location_ID"
    ),
    "JP07": (
        "Home_Location_ID",
        "Preferred_Dining_Location_ID"
    ),
    "JP08": (
        "Home_Location_ID",
        "Preferred_Recreation_Location_ID"
    )
}


for purpose_id, (
    pickup_column,
    dropoff_column
) in persistent_rules.items():

    journeys = opportunities.loc[
        opportunities["Purpose_ID"]
        == purpose_id
    ]


    if not journeys[
        "Pickup_Location_ID"
    ].eq(
        journeys[pickup_column]
    ).all():

        raise ValueError(
            f"Pickup rule violation: {purpose_id}"
        )


    if not journeys[
        "Dropoff_Location_ID"
    ].eq(
        journeys[dropoff_column]
    ).all():

        raise ValueError(
            f"Drop-off rule violation: {purpose_id}"
        )


    print(
        f"{purpose_id} persistent route: PASS"
    )


print("Persistent location validation: PASS")


# Validate location category rules
location_type_lookup = (
    location_lookup["Location_Type"]
)


category_rules = [
    (
        "JP03",
        "Dropoff_Location_ID",
        business_location_types
    ),
    (
        "JP09",
        "Dropoff_Location_ID",
        ["AIR"]
    ),
    (
        "JP10",
        "Pickup_Location_ID",
        ["AIR"]
    ),
    (
        "JP11",
        "Dropoff_Location_ID",
        ["MED"]
    ),
    (
        "JP12",
        "Dropoff_Location_ID",
        ["TRN"]
    ),
    (
        "JP13",
        "Dropoff_Location_ID",
        errand_location_types
    ),
    (
        "JP14",
        "Pickup_Location_ID",
        return_location_types
    )
]


for purpose_id, column, eligible_types in (
    category_rules
):

    journeys = opportunities.loc[
        opportunities["Purpose_ID"]
        == purpose_id
    ]


    assigned_types = journeys[column].map(
        location_type_lookup
    )


    if not assigned_types.isin(
        eligible_types
    ).all():

        raise ValueError(
            f"Location category violation: "
            f"{purpose_id}"
        )


    print(
        f"{purpose_id} location category: PASS"
    )


print("Location category validation: PASS")


# Validate remaining persistent endpoints
endpoint_rules = [
    ("JP03", "Pickup_Location_ID", "Work_Location_ID"),
    ("JP09", "Pickup_Location_ID", "Home_Location_ID"),
    ("JP10", "Dropoff_Location_ID", "Home_Location_ID"),
    ("JP11", "Pickup_Location_ID", "Home_Location_ID"),
    ("JP12", "Pickup_Location_ID", "Home_Location_ID"),
    ("JP13", "Pickup_Location_ID", "Home_Location_ID"),
    ("JP14", "Dropoff_Location_ID", "Home_Location_ID")
]


for purpose_id, actual_column, expected_column in (
    endpoint_rules
):

    journeys = opportunities.loc[
        opportunities["Purpose_ID"] == purpose_id
    ]

    if not journeys[actual_column].eq(
        journeys[expected_column]
    ).all():

        raise ValueError(
            f"Endpoint rule violation: {purpose_id}"
        )


print("Remaining endpoint validation: PASS")


if len(opportunities) != total_opportunities:

    raise ValueError(
        "Opportunity count changed unexpectedly."
    )


print("Opportunity count preservation: PASS")

print("Geographical assignment validation: PASS")


print("\nGeographical assignment preview:")


preview_columns = [
    "Opportunity_ID",
    "Customer_ID",
    "Actual_Journey_Purpose",
    "Pickup_Location_ID",
    "Dropoff_Location_ID"
]


print(
    opportunities[preview_columns]
    .head(15)
    .to_string(index=False)
)


# Derive geographical attributes
region_lookup = location_lookup["Region"]

zone_lookup = location_lookup["Zone"]


pickup_regions = (
    opportunities["Pickup_Location_ID"]
    .map(region_lookup)
)


dropoff_regions = (
    opportunities["Dropoff_Location_ID"]
    .map(region_lookup)
)


pickup_zones = (
    opportunities["Pickup_Location_ID"]
    .map(zone_lookup)
)


dropoff_zones = (
    opportunities["Dropoff_Location_ID"]
    .map(zone_lookup)
)


print("\nPickup region distribution:")

print(
    pickup_regions.value_counts()
    .to_string()
)


print("\nDrop-off region distribution:")

print(
    dropoff_regions.value_counts()
    .to_string()
)


print("\nRegional origin-destination matrix:")

print(
    pd.crosstab(
        pickup_regions,
        dropoff_regions,
        rownames=["Pickup_Region"],
        colnames=["Dropoff_Region"],
        margins=True
    ).to_string()
)


# Identify same-zone journeys
same_zone = pickup_zones.eq(
    dropoff_zones
)


print("\nSame-zone journey statistics:")

print(
    f"Same-zone journeys: "
    f"{same_zone.sum():,}"
)

print(
    f"Different-zone journeys: "
    f"{(~same_zone).sum():,}"
)

print(
    f"Same-zone percentage: "
    f"{same_zone.mean() * 100:.2f}%"
)


# Identify frequently occurring routes
route_counts = (
    opportunities.groupby(
        [
            "Pickup_Location_ID",
            "Dropoff_Location_ID"
        ]
    )
    .size()
    .sort_values(ascending=False)
)


print("\nTop 10 aggregate routes:")

print(
    route_counts.head(10)
    .to_string()
)


print(
    f"\nUnique directional routes: "
    f"{len(route_counts):,}"
)


# Identify repeated customer routes
customer_route_counts = (
    opportunities.groupby(
        [
            "Customer_ID",
            "Pickup_Location_ID",
            "Dropoff_Location_ID"
        ]
    )
    .size()
)


repeated_routes = customer_route_counts[
    customer_route_counts >= 2
]


print("\nCustomer route recurrence:")

print(
    f"Unique customer-route combinations: "
    f"{len(customer_route_counts):,}"
)

print(
    f"Repeated customer-route combinations: "
    f"{len(repeated_routes):,}"
)

print(
    f"Opportunities on repeated customer routes: "
    f"{repeated_routes.sum():,}"
)

print(
    f"Repeated-route opportunity percentage: "
    f"{repeated_routes.sum() / total_opportunities * 100:.2f}%"
)


print(
    "\nGeographical assignments generated successfully."
)

print("Workbook remains unchanged.")


print("\nValidating distance and duration assumptions...")


# Retrieve validated numerical parameters
def get_numeric_parameter(
    parameter_name,
    minimum=0,
    strictly_positive=False
):

    value = float(
        assumptions[parameter_name]
    )

    if not np.isfinite(value):

        raise ValueError(
            f"Non-finite parameter: {parameter_name}"
        )


    if value < minimum:

        raise ValueError(
            f"Parameter below minimum: "
            f"{parameter_name}"
        )


    if strictly_positive and value <= 0:

        raise ValueError(
            f"Parameter must be positive: "
            f"{parameter_name}"
        )


    return value


road_factor = get_numeric_parameter(
    "Road_Distance_Factor",
    minimum=1
)


same_zone_min = get_numeric_parameter(
    "Same_Zone_Min_Distance",
    strictly_positive=True
)


same_zone_max = get_numeric_parameter(
    "Same_Zone_Max_Distance",
    strictly_positive=True
)


peak_speed = get_numeric_parameter(
    "Peak_Travel_Speed",
    strictly_positive=True
)


off_peak_speed = get_numeric_parameter(
    "Off_Peak_Travel_Speed",
    strictly_positive=True
)


fixed_overhead = get_numeric_parameter(
    "Fixed_Journey_Overhead"
)


if same_zone_max < same_zone_min:

    raise ValueError(
        "Invalid same-zone distance range."
    )


if peak_speed > off_peak_speed:

    raise ValueError(
        "Peak speed exceeds off-peak speed."
    )


print("Distance and duration assumptions: PASS")


# Calculate straight-line geographical distance
def haversine_distance(
    lat1,
    lon1,
    lat2,
    lon2
):

    earth_radius_km = 6371


    lat1 = np.radians(lat1)

    lon1 = np.radians(lon1)

    lat2 = np.radians(lat2)

    lon2 = np.radians(lon2)


    delta_lat = lat2 - lat1

    delta_lon = lon2 - lon1


    a = (
        np.sin(delta_lat / 2) ** 2
        +
        np.cos(lat1)
        * np.cos(lat2)
        * np.sin(delta_lon / 2) ** 2
    )


    a = np.clip(a, 0, 1)


    return (
        2
        * earth_radius_km
        * np.arcsin(np.sqrt(a))
    )


print("\nCalculating geographical distances...")


# Retrieve pickup coordinates
pickup_coordinates = location_lookup.loc[
    opportunities["Pickup_Location_ID"]
]


# Retrieve drop-off coordinates
dropoff_coordinates = location_lookup.loc[
    opportunities["Dropoff_Location_ID"]
]


# Calculate straight-line distances
straight_line_distances = haversine_distance(
    pickup_coordinates["Latitude"].to_numpy(),
    pickup_coordinates["Longitude"].to_numpy(),
    dropoff_coordinates["Latitude"].to_numpy(),
    dropoff_coordinates["Longitude"].to_numpy()
)


if not np.isfinite(
    straight_line_distances
).all():

    raise ValueError(
        "Invalid geographical distances."
    )


if (straight_line_distances < 0).any():

    raise ValueError(
        "Negative geographical distances."
    )


print(
    "Straight-line distance calculation: PASS"
)


print("\nEstimating road distances...")


# Estimate different-zone road distances
road_distances = (
    straight_line_distances * road_factor
)


# Identify same-zone records
same_zone_mask = same_zone.to_numpy()


# Store consistent same-zone route distances
local_route_distances = {}


same_zone_indices = np.flatnonzero(
    same_zone_mask
)


for position in same_zone_indices:

    pickup_id = opportunities[
        "Pickup_Location_ID"
    ].iat[position]


    dropoff_id = opportunities[
        "Dropoff_Location_ID"
    ].iat[position]


    # Create an unordered route key
    route_key = tuple(
        sorted(
            [pickup_id, dropoff_id]
        )
    )


    if route_key not in local_route_distances:

        local_route_distances[route_key] = (
            rng.uniform(
                low=same_zone_min,
                high=same_zone_max
            )
        )


    road_distances[position] = (
        local_route_distances[route_key]
    )


# Store estimated road distances
opportunities["Distance_KM"] = (
    np.round(
        road_distances,
        2
    )
)


print(
    f"Same-zone opportunities adjusted: "
    f"{same_zone_mask.sum():,}"
)


print(
    f"Unique same-zone route distances: "
    f"{len(local_route_distances):,}"
)


print("Road distance estimation completed.")


print("\nEstimating journey durations...")


# Identify peak-period journeys
peak_periods = [
    "Morning_Peak",
    "Evening_Peak"
]


peak_mask = opportunities[
    "Time_Period"
].isin(
    peak_periods
).to_numpy()


# Assign effective travel speeds
travel_speeds = np.where(
    peak_mask,
    peak_speed,
    off_peak_speed
)


# Estimate journey duration
estimated_minutes = (
    opportunities["Distance_KM"]
    .to_numpy(dtype=float)
    / travel_speeds
    * 60
    + fixed_overhead
)


# Round upwards to whole minutes
opportunities[
    "Estimated_Duration_Minutes"
] = np.ceil(
    estimated_minutes
).astype(int)


print("Journey duration estimation completed.")


print("\nValidating distance and duration estimates...")


distances = opportunities[
    "Distance_KM"
].to_numpy(dtype=float)


durations = opportunities[
    "Estimated_Duration_Minutes"
].to_numpy(dtype=float)


# Validate distance completeness and positivity
if (
    not np.isfinite(distances).all()
    or (distances <= 0).any()
):

    raise ValueError(
        "Invalid estimated road distances."
    )


print("Positive distance validation: PASS")


# Validate same-zone distance boundaries
local_distances = distances[
    same_zone_mask
]


if (
    (local_distances < same_zone_min - 0.005).any()
    or
    (local_distances > same_zone_max + 0.005).any()
):

    raise ValueError(
        "Same-zone distance outside valid range."
    )


print("Same-zone distance validation: PASS")


# Validate different-zone distance calculation
expected_road_distances = np.round(
    straight_line_distances[~same_zone_mask]
    * road_factor,
    2
)


np.testing.assert_allclose(
    distances[~same_zone_mask],
    expected_road_distances,
    rtol=0,
    atol=1e-8
)


print("Different-zone distance validation: PASS")


# Validate directional route consistency
route_distance_counts = (
    opportunities.groupby(
        [
            "Pickup_Location_ID",
            "Dropoff_Location_ID"
        ]
    )["Distance_KM"]
    .nunique()
)


if (route_distance_counts > 1).any():

    raise ValueError(
        "Inconsistent distances for recurring routes."
    )


print("Recurring route distance validation: PASS")


# Validate journey duration values
if (
    not np.isfinite(durations).all()
    or (durations <= 0).any()
    or (durations % 1 != 0).any()
):

    raise ValueError(
        "Invalid journey durations."
    )


print("Positive integer duration validation: PASS")


# Validate duration calculation
expected_durations = np.ceil(
    distances / travel_speeds * 60
    + fixed_overhead
)


np.testing.assert_array_equal(
    durations,
    expected_durations
)


print("Duration calculation validation: PASS")


# Validate peak and off-peak business logic
test_distance = 10


test_peak_duration = np.ceil(
    test_distance / peak_speed * 60
    + fixed_overhead
)


test_off_peak_duration = np.ceil(
    test_distance / off_peak_speed * 60
    + fixed_overhead
)


if test_peak_duration < test_off_peak_duration:

    raise ValueError(
        "Peak journey duration logic failed."
    )


print("Peak duration business logic: PASS")


# Confirm opportunity count
if len(opportunities) != total_opportunities:

    raise ValueError(
        "Opportunity count changed unexpectedly."
    )


print("Opportunity count preservation: PASS")

print("Distance and duration validation: PASS")


print("\nJourney distance statistics (KM):")


print(
    opportunities["Distance_KM"]
    .describe()
    .round(2)
    .to_string()
)


print("\nJourney duration statistics (minutes):")


print(
    opportunities[
        "Estimated_Duration_Minutes"
    ]
    .describe()
    .round(2)
    .to_string()
)


print("\nDistance statistics by journey purpose:")


print(
    opportunities.groupby(
        "Actual_Journey_Purpose"
    )["Distance_KM"]
    .agg(
        ["count", "mean", "median", "min", "max"]
    )
    .round(2)
    .to_string()
)


print("\nDuration statistics by time period:")


print(
    opportunities.groupby(
        "Time_Period"
    )["Estimated_Duration_Minutes"]
    .agg(
        ["count", "mean", "median", "min", "max"]
    )
    .reindex(time_periods)
    .round(2)
    .to_string()
)


print("\nSame-zone distance statistics:")


print(
    opportunities.loc[
        same_zone,
        "Distance_KM"
    ]
    .describe()
    .round(2)
    .to_string()
)


print("\nDifferent-zone distance statistics:")


print(
    opportunities.loc[
        ~same_zone,
        "Distance_KM"
    ]
    .describe()
    .round(2)
    .to_string()
)


print("\nDistance and duration preview:")


preview_columns = [
    "Opportunity_ID",
    "Customer_ID",
    "Pickup_Location_ID",
    "Dropoff_Location_ID",
    "Time_Period",
    "Distance_KM",
    "Estimated_Duration_Minutes"
]


print(
    opportunities[preview_columns]
    .head(15)
    .to_string(index=False)
)


print(
    f"\nTotal estimated journey distance: "
    f"{distances.sum():,.2f} KM"
)


print(
    f"Total estimated journey duration: "
    f"{durations.sum():,.0f} minutes"
)


print(
    f"Total ride opportunities: "
    f"{len(opportunities):,}"
)


print(
    "\nDistance and duration estimates "
    "generated successfully."
)


print("Workbook remains unchanged.")


print("\nPreparing final ride opportunity dataset...")


output_columns = [
    "Opportunity_ID",
    "Customer_ID",
    "Simulation_Day",
    "Journey_Date",
    "Day_Of_Week",
    "Is_Weekend",
    "Experiment_Phase",
    "Purpose_ID",
    "Actual_Journey_Purpose",
    "Journey_Type",
    "Time_Period",
    "Departure_Hour",
    "Pickup_Location_ID",
    "Dropoff_Location_ID",
    "Distance_KM",
    "Estimated_Duration_Minutes"
]


missing_columns = [
    column
    for column in output_columns
    if column not in opportunities.columns
]


if missing_columns:

    raise ValueError(
        f"Missing output columns: "
        f"{missing_columns}"
    )


ride_opportunities = (
    opportunities[output_columns]
    .copy()
    .reset_index(drop=True)
)


print("Output schema prepared.")

print(
    f"Output records: "
    f"{len(ride_opportunities):,}"
)

print(
    f"Output columns: "
    f"{len(ride_opportunities.columns)}"
)


print("\nPerforming consolidated dataset validation...")


# Test 1: Output schema
if list(ride_opportunities.columns) != output_columns:

    raise ValueError(
        "Final output schema mismatch."
    )


print("01 - Output schema: PASS")


# Test 2: Record count
if len(ride_opportunities) != total_opportunities:

    raise ValueError(
        "Final record count mismatch."
    )


print("02 - Record count: PASS")


# Test 3: Data completeness
if ride_opportunities.isna().any().any():

    raise ValueError(
        "Missing values in final dataset."
    )


print("03 - Data completeness: PASS")


# Test 4: Primary key integrity
if not ride_opportunities[
    "Opportunity_ID"
].is_unique:

    raise ValueError(
        "Duplicate opportunity IDs."
    )


print("04 - Primary key integrity: PASS")


# Test 5: Customer foreign key
if not ride_opportunities[
    "Customer_ID"
].isin(
    customers["Customer_ID"]
).all():

    raise ValueError(
        "Invalid customer foreign key."
    )


print("05 - Customer foreign key: PASS")


# Test 6: Location foreign keys
for column in [
    "Pickup_Location_ID",
    "Dropoff_Location_ID"
]:

    if not ride_opportunities[column].isin(
        locations["Location_ID"]
    ).all():

        raise ValueError(
            f"Invalid location foreign key: "
            f"{column}"
        )


print("06 - Location foreign keys: PASS")


# Test 7: Journey purpose mapping
purpose_lookup = purposes.set_index(
    "Purpose_ID"
)["Journey_Purpose"]


expected_purposes = ride_opportunities[
    "Purpose_ID"
].map(
    purpose_lookup
)


if not ride_opportunities[
    "Actual_Journey_Purpose"
].eq(
    expected_purposes
).all():

    raise ValueError(
        "Journey purpose mapping mismatch."
    )


print("07 - Journey purpose mapping: PASS")


# Test 8: Observation period
if not ride_opportunities[
    "Journey_Date"
].between(
    start_date,
    end_date
).all():

    raise ValueError(
        "Journey date outside observation period."
    )


print("08 - Observation period: PASS")


# Test 9: Customer opportunity reconciliation
expected_counts = customer_profiles.set_index(
    "Customer_ID"
)["Opportunity_Count"].sort_index()


actual_counts = (
    ride_opportunities.groupby(
        "Customer_ID"
    )
    .size()
    .reindex(
        expected_counts.index,
        fill_value=0
    )
)


np.testing.assert_array_equal(
    actual_counts.to_numpy(),
    expected_counts.to_numpy()
)


print("09 - Customer reconciliation: PASS")


# Test 10: Numerical integrity
for column in [
    "Distance_KM",
    "Estimated_Duration_Minutes"
]:

    values = ride_opportunities[
        column
    ].to_numpy(dtype=float)


    if (
        not np.isfinite(values).all()
        or (values <= 0).any()
    ):

        raise ValueError(
            f"Invalid numerical values: {column}"
        )


print("10 - Numerical integrity: PASS")


# Test 11: Reverse route distance consistency
unordered_route_keys = [
    tuple(sorted([pickup, dropoff]))

    for pickup, dropoff in zip(
        ride_opportunities["Pickup_Location_ID"],
        ride_opportunities["Dropoff_Location_ID"]
    )
]


reverse_route_check = pd.DataFrame({
    "Route_Key": unordered_route_keys,
    "Distance_KM": ride_opportunities[
        "Distance_KM"
    ].to_numpy()
})


reverse_route_counts = (
    reverse_route_check.groupby(
        "Route_Key"
    )["Distance_KM"]
    .nunique()
)


if (reverse_route_counts > 1).any():

    raise ValueError(
        "Reverse route distance inconsistency."
    )


print("11 - Reverse route consistency: PASS")


# Test 12: Boolean field integrity
if not pd.api.types.is_bool_dtype(
    ride_opportunities["Is_Weekend"]
):

    raise ValueError(
        "Invalid weekend indicator data type."
    )


print("12 - Boolean field integrity: PASS")


print("\nConsolidated validation: 12/12 PASS")


print("\nFinal ride opportunity dataset summary:")


print(
    f"Records: "
    f"{len(ride_opportunities):,}"
)


print(
    f"Columns: "
    f"{len(ride_opportunities.columns)}"
)


print(
    f"Total data cells: "
    f"{ride_opportunities.size:,}"
)


print(
    f"Missing values: "
    f"{ride_opportunities.isna().sum().sum():,}"
)


print(
    f"Duplicate opportunity IDs: "
    f"{ride_opportunities['Opportunity_ID'].duplicated().sum():,}"
)


print(
    f"Unique customers: "
    f"{ride_opportunities['Customer_ID'].nunique():,}"
)


print(
    f"Unique journey purposes: "
    f"{ride_opportunities['Purpose_ID'].nunique():,}"
)


print(
    f"Unique journey dates: "
    f"{ride_opportunities['Journey_Date'].nunique():,}"
)


print("\nFinal dataset data types:")


print(
    ride_opportunities.dtypes.to_string()
)


print("\nFinal dataset preview:")


print(
    ride_opportunities.head(5)
    .to_string(index=False)
)


print(
    "\nRide opportunity dataset "
    "prepared successfully."
)


print("Dataset ready for Excel export.")

print("Workbook remains unchanged.")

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


temp_path = PROJECT_DIR / (
    f"{WORKBOOK_PATH.stem}_{timestamp}_temp.xlsx"
)


shutil.copy2(
    WORKBOOK_PATH,
    backup_path
)


if not backup_path.exists():

    raise FileNotFoundError(
        "Workbook backup was not created."
    )


print(f"Backup created: {backup_path.name}")

print("Backup creation: PASS")

print("\nWriting ride opportunity dataset...")


export_workbook = load_workbook(
    WORKBOOK_PATH
)


try:

    worksheet = export_workbook[
        OPPORTUNITIES_SHEET
    ]


    # Remove existing tables from the dedicated output sheet
    for table_name in list(worksheet.tables):

        del worksheet.tables[table_name]


    # Clear existing worksheet rows
    worksheet.delete_rows(
        1,
        worksheet.max_row
    )


    # Write column headers
    worksheet.append(
        output_columns
    )


    # Write all ride opportunity records
    for record in ride_opportunities.itertuples(
        index=False,
        name=None
    ):

        worksheet.append(record)


    print(
        f"Records written: "
        f"{len(ride_opportunities):,}"
    )


    # Determine Excel table boundaries
    last_column = get_column_letter(
        len(output_columns)
    )


    last_row = len(ride_opportunities) + 1


    table_range = (
        f"A1:{last_column}{last_row}"
    )


    # Create the structured Excel table
    opportunity_table = Table(
        displayName=OPPORTUNITIES_TABLE,
        ref=table_range
    )


    opportunity_table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )


    worksheet.add_table(
        opportunity_table
    )


    print(
        f"Excel table created: "
        f"{OPPORTUNITIES_TABLE}"
    )


    print(
        f"Table range: {table_range}"
    )


    # Freeze headers and identification columns
    worksheet.freeze_panes = "C2"


    # Format column widths
    for position, column in enumerate(
        output_columns,
        start=1
    ):

        column_letter = get_column_letter(
            position
        )


        worksheet.column_dimensions[
            column_letter
        ].width = max(
            len(column) + 3,
            18
        )


    # Format header row
    worksheet.row_dimensions[1].height = 25


    for cell in worksheet[1]:

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )


    # Apply date and numerical formats
    for row in worksheet.iter_rows(
        min_row=2,
        max_row=last_row
    ):

        row[3].number_format = "yyyy-mm-dd"

        row[14].number_format = "0.00"

        row[15].number_format = "0"


    # Save temporary workbook
    export_workbook.save(
        temp_path
    )


    print(
        f"Temporary workbook saved: "
        f"{temp_path.name}"
    )


finally:

    export_workbook.close()


print("Temporary workbook creation: PASS")

print("\nVerifying temporary workbook...")


verification_workbook = load_workbook(
    temp_path,
    data_only=True
)


try:

    verification_sheet = verification_workbook[
        OPPORTUNITIES_SHEET
    ]


    # Test 1: Table existence
    if OPPORTUNITIES_TABLE not in verification_sheet.tables:

        raise ValueError(
            "Exported opportunity table not found."
        )


    print("01 - Exported table existence: PASS")


    # Test 2: Table boundaries
    actual_table_range = verification_sheet.tables[
        OPPORTUNITIES_TABLE
    ].ref


    if actual_table_range != table_range:

        raise ValueError(
            "Exported table range mismatch."
        )


    print("02 - Exported table range: PASS")


    # Read exported records
    exported_opportunities = read_excel_table(
        verification_workbook,
        OPPORTUNITIES_SHEET,
        OPPORTUNITIES_TABLE
    )


    # Test 3: Column headers
    if list(exported_opportunities.columns) != output_columns:

        raise ValueError(
            "Exported column headers mismatch."
        )


    print("03 - Exported column headers: PASS")


    # Test 4: Record count
    if len(exported_opportunities) != total_opportunities:

        raise ValueError(
            "Exported record count mismatch."
        )


    print("04 - Exported record count: PASS")


    # Normalise date precision
    expected_export = ride_opportunities.copy()


    expected_export["Journey_Date"] = pd.to_datetime(
        expected_export["Journey_Date"]
    ).astype("datetime64[us]")


    exported_opportunities["Journey_Date"] = pd.to_datetime(
        exported_opportunities["Journey_Date"]
    ).astype("datetime64[us]")


    # Test 5: Complete dataset comparison
    pd.testing.assert_frame_equal(
        exported_opportunities.reset_index(drop=True),
        expected_export.reset_index(drop=True),
        check_dtype=False,
        check_exact=True
    )


    print("05 - Full dataset comparison: PASS")


    # Define upstream reference tables
    upstream_tables = [

        (
            ASSUMPTIONS_SHEET,
            ASSUMPTIONS_TABLE,
            assumptions_df
        ),

        (
            CUSTOMERS_SHEET,
            CUSTOMERS_TABLE,
            customers
        ),

        (
            LOCATIONS_SHEET,
            LOCATIONS_TABLE,
            locations
        ),

        (
            PROFILES_SHEET,
            PROFILES_TABLE,
            profiles
        ),

        (
            RULES_SHEET,
            PURPOSES_TABLE,
            purposes
        ),

        (
            RULES_SHEET,
            PURPOSE_WEIGHTS_TABLE,
            purpose_weights
        ),

        (
            RULES_SHEET,
            URGENCY_WEIGHTS_TABLE,
            urgency_weights
        ),

        (
            RULES_SHEET,
            TIME_WEIGHTS_TABLE,
            time_weights
        )

    ]


    # Tests 6 to 13: Upstream table preservation
    for test_number, (
        sheet_name,
        table_name,
        original_data
    ) in enumerate(
        upstream_tables,
        start=6
    ):

        verified_data = read_excel_table(
            verification_workbook,
            sheet_name,
            table_name
        )


        pd.testing.assert_frame_equal(
            verified_data.reset_index(drop=True),
            original_data.reset_index(drop=True),
            check_dtype=False,
            check_exact=True
        )


        print(
            f"{test_number:02d} - "
            f"{table_name} preservation: PASS"
        )


finally:

    verification_workbook.close()


print("\nExport verification: 13/13 PASS")

print("\nFinalising workbook export...")


if not temp_path.exists():

    raise FileNotFoundError(
        "Verified temporary workbook not found."
    )


if not backup_path.exists():

    raise FileNotFoundError(
        "Backup workbook not found."
    )


temp_path.replace(
    WORKBOOK_PATH
)


print("Original workbook replacement: PASS")


print("\nRide opportunity export completed successfully.")


print(f"Workbook: {WORKBOOK_PATH.name}")

print(f"Worksheet: {OPPORTUNITIES_SHEET}")

print(f"Table: {OPPORTUNITIES_TABLE}")

print(f"Table range: {table_range}")

print(f"Exported records: {total_opportunities:,}")

print(f"Exported columns: {len(output_columns)}")

print(f"Backup retained: {backup_path.name}")


