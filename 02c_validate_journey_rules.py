
from pathlib import Path

import pandas as pd
import numpy as np

from openpyxl import load_workbook


# Project configuration
PROJECT_DIR = Path(__file__).resolve().parent

WORKBOOK_PATH = PROJECT_DIR / (
    "Competitive_Customer_Engagement_Model_v1.xlsx"
)

ASSUMPTIONS_SHEET = "01_Assumptions"
ASSUMPTIONS_TABLE = "tblAssumptions"

RULES_SHEET = "06_Journey_Purpose_Rules"

PURPOSES_TABLE = "tblJourneyPurposes"
PURPOSE_WEIGHTS_TABLE = "tblPurposeWeights"
URGENCY_WEIGHTS_TABLE = "tblUrgencyWeights"
TIME_WEIGHTS_TABLE = "tblPurposeTimeWeights"


# Check workbook availability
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

print(f"Assumptions: {len(assumptions_df)}")
print(f"Journey purposes: {len(purposes)}")
print(f"Purpose weight records: {len(purpose_weights)}")
print(f"Urgency weight records: {len(urgency_weights)}")
print(f"Temporal weight records: {len(time_weights)}")


# Define expected categories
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

day_types = [
    "Weekday",
    "Weekend"
]


# Reusable schema validation function
def validate_schema(
    dataframe,
    expected_columns,
    dataset_name
):

    if list(dataframe.columns) != expected_columns:

        raise ValueError(
            f"{dataset_name}: incorrect column headers."
        )

    if dataframe.empty:

        raise ValueError(
            f"{dataset_name}: dataset is empty."
        )

    if dataframe.isna().any().any():

        raise ValueError(
            f"{dataset_name}: missing values detected."
        )

    print(f"{dataset_name} schema validation: PASS")


print("\nValidating table schemas...")


validate_schema(
    assumptions_df,
    [
        "Parameter_ID",
        "Category",
        "Parameter",
        "Value",
        "Unit",
        "Source"
    ],
    "Assumptions"
)

validate_schema(
    purposes,
    [
        "Purpose_ID",
        "Journey_Purpose",
        "Description"
    ],
    "Journey purpose master"
)

validate_schema(
    purpose_weights,
    ["Purpose_ID"] + employment_categories,
    "Purpose weights"
)

validate_schema(
    urgency_weights,
    ["Purpose_ID"] + urgency_categories,
    "Urgency weights"
)

validate_schema(
    time_weights,
    ["Purpose_ID", "Day_Type"] + time_periods,
    "Temporal weights"
)


print("\nValidating keys and relationships...")


# Validate assumption keys
if assumptions_df["Parameter_ID"].duplicated().any():

    raise ValueError(
        "Duplicate assumption IDs detected."
    )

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

print("Assumption key validation: PASS")


# Expected journey purpose definitions
expected_purposes = {
    "JP01": "Work_Commute",
    "JP02": "Work_Return",
    "JP03": "Business_Travel",
    "JP04": "Education_Commute",
    "JP05": "Education_Return",
    "JP06": "Shopping",
    "JP07": "Dining",
    "JP08": "Leisure",
    "JP09": "Airport_Departure",
    "JP10": "Airport_Arrival",
    "JP11": "Medical_Appointment",
    "JP12": "Transport_Connection",
    "JP13": "Personal_Errand",
    "JP14": "Return_Home"
}


# Validate journey purpose master
if purposes["Purpose_ID"].duplicated().any():

    raise ValueError(
        "Duplicate journey purpose IDs detected."
    )

if purposes["Journey_Purpose"].duplicated().any():

    raise ValueError(
        "Duplicate journey purpose names detected."
    )

actual_purposes = dict(
    zip(
        purposes["Purpose_ID"],
        purposes["Journey_Purpose"]
    )
)

if actual_purposes != expected_purposes:

    raise ValueError(
        "Journey purpose definitions do not match "
        "the expected model categories."
    )

purpose_ids = set(purposes["Purpose_ID"])

print("Journey purpose master key validation: PASS")


# Validate one-to-one reference tables
for name, dataframe in [
    ("Purpose weights", purpose_weights),
    ("Urgency weights", urgency_weights)
]:

    if dataframe["Purpose_ID"].duplicated().any():

        raise ValueError(
            f"{name}: duplicate purpose IDs."
        )

    if set(dataframe["Purpose_ID"]) != purpose_ids:

        raise ValueError(
            f"{name}: purpose ID mismatch."
        )

    print(f"{name} referential integrity: PASS")


# Validate temporal composite keys
if time_weights.duplicated(
    subset=["Purpose_ID", "Day_Type"]
).any():

    raise ValueError(
        "Duplicate temporal composite keys detected."
    )

expected_combinations = {
    (purpose_id, day_type)
    for purpose_id in purpose_ids
    for day_type in day_types
}

actual_combinations = set(
    zip(
        time_weights["Purpose_ID"],
        time_weights["Day_Type"]
    )
)

if actual_combinations != expected_combinations:

    raise ValueError(
        "Missing or invalid temporal rule combinations."
    )

print("Temporal composite key validation: PASS")

print("Referential integrity validation: PASS")


print("\nValidating probability distributions...")


# Reusable probability matrix validation
def validate_probability_matrix(
    dataframe,
    columns,
    axis,
    dataset_name
):

    values = dataframe[columns].apply(
        pd.to_numeric,
        errors="raise"
    )

    numeric_array = values.to_numpy(dtype=float)

    if not np.isfinite(numeric_array).all():

        raise ValueError(
            f"{dataset_name}: non-finite values detected."
        )

    if not (
        (numeric_array >= 0) &
        (numeric_array <= 1)
    ).all():

        raise ValueError(
            f"{dataset_name}: probabilities outside "
            "the valid range of 0 to 1."
        )

    totals = values.sum(axis=axis)

    if not np.allclose(
        totals.to_numpy(),
        1.0,
        rtol=0,
        atol=1e-8
    ):

        raise ValueError(
            f"{dataset_name}: probability totals "
            f"do not equal 1.\n{totals}"
        )

    print(f"{dataset_name} probability validation: PASS")

    return values


# Purpose probabilities sum down columns
purpose_weights[employment_categories] = (
    validate_probability_matrix(
        purpose_weights,
        employment_categories,
        axis=0,
        dataset_name="Journey purpose"
    )
)


# Urgency probabilities sum across rows
urgency_weights[urgency_categories] = (
    validate_probability_matrix(
        urgency_weights,
        urgency_categories,
        axis=1,
        dataset_name="Journey urgency"
    )
)


print("\nValidating employment eligibility rules...")


purpose_lookup = purpose_weights.set_index(
    "Purpose_ID"
)


# Work-related purposes
work_purposes = [
    "JP01",
    "JP02",
    "JP03"
]


# Education-related purposes
education_purposes = [
    "JP04",
    "JP05"
]


# Students and non-employed customers
# cannot generate work-related journeys
if (
    purpose_lookup.loc[
        work_purposes,
        ["Student", "Not_Employed"]
    ] != 0
).any().any():

    raise ValueError(
        "Ineligible work-related purpose detected."
    )


# Only students have education locations
if (
    purpose_lookup.loc[
        education_purposes,
        [
            "Employed",
            "Self_Employed",
            "Not_Employed"
        ]
    ] != 0
).any().any():

    raise ValueError(
        "Ineligible education purpose detected."
    )


print("Work-related journey eligibility: PASS")

print("Education-related journey eligibility: PASS")

print("Employment eligibility validation: PASS")


print("\nValidating temporal weights...")


# Convert temporal weights to numeric values
time_weights[time_periods] = (
    time_weights[time_periods].apply(
        pd.to_numeric,
        errors="raise"
    )
)

temporal_array = (
    time_weights[time_periods]
    .to_numpy(dtype=float)
)


# Validate finite values
if not np.isfinite(temporal_array).all():

    raise ValueError(
        "Non-finite temporal weights detected."
    )


# Validate non-negative weights
if (temporal_array < 0).any():

    raise ValueError(
        "Negative temporal weights detected."
    )


# At least one time period must remain available
if not (temporal_array > 0).any(axis=1).all():

    raise ValueError(
        "A temporal rule excludes all time periods."
    )


print("Temporal weight range validation: PASS")

print("Temporal weight availability validation: PASS")


# Retrieve baseline temporal probabilities
baseline_probabilities = {}


for day_type in day_types:

    baseline = np.array(
        [
            assumptions[
                f"{day_type}_{period}"
            ]
            for period in time_periods
        ],
        dtype=float
    )

    if not np.isfinite(baseline).all():

        raise ValueError(
            f"{day_type}: non-finite baseline probabilities."
        )

    if not (
        (baseline >= 0) &
        (baseline <= 1)
    ).all():

        raise ValueError(
            f"{day_type}: invalid baseline probabilities."
        )

    if not np.isclose(
        baseline.sum(),
        1.0,
        rtol=0,
        atol=1e-8
    ):

        raise ValueError(
            f"{day_type}: baseline probabilities "
            "do not sum to 1."
        )

    baseline_probabilities[day_type] = baseline

    print(
        f"{day_type} baseline probability validation: PASS"
    )


print("\nNormalising temporal probabilities...")


# Reusable temporal normalisation function
def normalise_temporal_probabilities(
    baseline,
    weights
):

    adjusted = baseline * weights

    total = adjusted.sum()

    if not np.isfinite(total) or total <= 0:

        raise ValueError(
            "Temporal normalisation has no valid "
            "positive probability mass."
        )

    probabilities = adjusted / total

    if not np.isclose(
        probabilities.sum(),
        1.0,
        rtol=0,
        atol=1e-8
    ):

        raise ValueError(
            "Normalised temporal probabilities "
            "do not sum to 1."
        )

    return probabilities


# Generate normalised temporal rules
normalised_records = []


for _, rule in time_weights.iterrows():

    purpose_id = rule["Purpose_ID"]

    day_type = rule["Day_Type"]

    baseline = baseline_probabilities[day_type]

    weights = rule[time_periods].to_numpy(
        dtype=float
    )

    probabilities = (
        normalise_temporal_probabilities(
            baseline,
            weights
        )
    )

    normalised_records.append(
        [purpose_id, day_type] +
        probabilities.tolist()
    )


normalised_time_weights = pd.DataFrame(
    normalised_records,
    columns=[
        "Purpose_ID",
        "Day_Type"
    ] + time_periods
)


print(
    f"Normalised temporal distributions: "
    f"{len(normalised_time_weights)}"
)

print("Temporal normalisation validation: PASS")


print("\nTesting temporal normalisation function...")


test_baseline = np.array(
    [0.05, 0.25, 0.25, 0.30, 0.15]
)


# Test 1: Neutral weights
neutral_weights = np.ones(5)

neutral_result = normalise_temporal_probabilities(
    test_baseline,
    neutral_weights
)

np.testing.assert_allclose(
    neutral_result,
    test_baseline,
    rtol=0,
    atol=1e-8
)

print("Neutral weight test: PASS")


# Test 2: Excluded time periods
exclusive_weights = np.array(
    [0, 1, 0, 0, 0]
)

exclusive_result = normalise_temporal_probabilities(
    test_baseline,
    exclusive_weights
)

np.testing.assert_allclose(
    exclusive_result,
    np.array([0, 1, 0, 0, 0]),
    rtol=0,
    atol=1e-8
)

print("Time period exclusion test: PASS")


# Test 3: Relative weighting
increased_weights = np.array(
    [1, 2, 1, 1, 1]
)

increased_result = normalise_temporal_probabilities(
    test_baseline,
    increased_weights
)

if increased_result[1] <= test_baseline[1]:

    raise AssertionError(
        "Increasing a positive weight did not "
        "increase its probability."
    )

print("Relative weighting test: PASS")


# Test 4: Scale invariance
scaled_result = normalise_temporal_probabilities(
    test_baseline,
    increased_weights * 10
)

np.testing.assert_allclose(
    increased_result,
    scaled_result,
    rtol=0,
    atol=1e-8
)

print("Weight scale invariance test: PASS")


# Test 5: Invalid zero-weight distribution
try:

    normalise_temporal_probabilities(
        test_baseline,
        np.zeros(5)
    )

except ValueError:

    print("Zero-weight rejection test: PASS")

else:

    raise AssertionError(
        "Zero-weight distribution was not rejected."
    )


print("\nValidating temporal business logic...")


temporal_lookup = (
    normalised_time_weights.set_index(
        ["Purpose_ID", "Day_Type"]
    )
)


# Test selected expected temporal relationships
business_rules = [
    (
        "JP01",
        "Weekday",
        "Morning_Peak",
        "Evening_Peak",
        "Work commute morning preference"
    ),
    (
        "JP02",
        "Weekday",
        "Evening_Peak",
        "Morning_Peak",
        "Work return evening preference"
    ),
    (
        "JP04",
        "Weekday",
        "Morning_Peak",
        "Night",
        "Education commute morning preference"
    ),
    (
        "JP06",
        "Weekday",
        "Midday",
        "Early_Morning",
        "Shopping daytime preference"
    ),
    (
        "JP08",
        "Weekday",
        "Evening_Peak",
        "Morning_Peak",
        "Leisure evening preference"
    ),
    (
        "JP11",
        "Weekday",
        "Midday",
        "Night",
        "Medical appointment daytime preference"
    )
]


for (
    purpose_id,
    day_type,
    preferred_period,
    comparison_period,
    description
) in business_rules:

    rule = temporal_lookup.loc[
        (purpose_id, day_type)
    ]

    if (
        rule[preferred_period] <=
        rule[comparison_period]
    ):

        raise AssertionError(
            f"Business rule failed: {description}"
        )

    print(f"{description}: PASS")


print("Temporal business logic validation: PASS")


print("\nJourney purpose probability totals:")

print(
    purpose_weights[employment_categories]
    .sum()
    .round(4)
    .to_string()
)


print("\nJourney urgency probability totals:")

urgency_totals = urgency_weights[
    urgency_categories
].sum(axis=1)

print(
    pd.DataFrame({
        "Purpose_ID": urgency_weights["Purpose_ID"],
        "Probability_Total": urgency_totals
    }).to_string(index=False)
)


# Attach descriptive journey purpose names
temporal_diagnostics = (
    normalised_time_weights.merge(
        purposes[
            ["Purpose_ID", "Journey_Purpose"]
        ],
        on="Purpose_ID",
        how="left",
        validate="many_to_one"
    )
)


print("\nNormalised weekday temporal probabilities:")

print(
    temporal_diagnostics.loc[
        temporal_diagnostics["Day_Type"] == "Weekday",
        ["Journey_Purpose"] + time_periods
    ].round(4).to_string(index=False)
)


print("\nNormalised weekend temporal probabilities:")

print(
    temporal_diagnostics.loc[
        temporal_diagnostics["Day_Type"] == "Weekend",
        ["Journey_Purpose"] + time_periods
    ].round(4).to_string(index=False)
)


# Final validation summary
print("\nJourney purpose rules validation summary:")

print(f"Journey purposes: {len(purposes)}")

print(f"Employment categories: {len(employment_categories)}")

print(f"Urgency categories: {len(urgency_categories)}")

print(f"Day types: {len(day_types)}")

print(f"Time periods: {len(time_periods)}")

print(
    f"Valid temporal distributions: "
    f"{len(normalised_time_weights)}"
)

print("\nAll journey purpose rules validated successfully.")

print("Workbook remains unchanged.")

