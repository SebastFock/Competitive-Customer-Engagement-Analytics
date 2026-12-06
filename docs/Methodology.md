# Methodology

## Scope and design
90 days from 1 September 2026, split into three 30-day phases. Baseline September informs segmentation; October is the counterfactual promotion window; November is untreated, not evidence of post-promotion retention. Fixed seeds 42–47 support repeatability. All inputs are illustrative assumptions.

## Pipeline
1. Generate customer segments, beta-distributed sensitivities and brand preferences, Poisson ride frequency, tenure and membership.
2. Generate representative zone/type locations from 26 approximate Singapore zones and subjective weights. Assign persistent home/work/education and preferred destinations using weighted distance decay.
3. Generate ride opportunities conditional on employment, purpose, urgency and day-type time weights. Approximate road distance from Haversine distance times 1.3; same-zone distances 1–4 km. Duration uses assumed peak/off-peak speeds and overhead.
4. Generate region/hour marketplace demand and supply indices with independent variation; pressure = demand / supply. These are not driver counts.
5. Generate Grab, representative licensed competitor and informal ride quotes. Licensed fare = max(minimum, (base + distance charge + duration charge) × surge × variation). Availability and ETA depend on pressure. Unavailable alternatives have no ETA.
6. Choose minimum adjusted generalised cost among eligible alternatives and outside option. Cost = price weight × fare + waiting value × urgency multiplier × ETA + risk penalty − brand adjustment; subtract fixed Gumbel utility noise. Eligibility reflects simulated platform segment and availability.
7. Segment customers using baseline observable Grab quote/booking features only: conversion, fare-index response and ETA response. Minimum evidence and threshold rules classify high conversion, price responsive, time responsive, mixed, low conversion or insufficient evidence. Hidden traits are used only for diagnostic evaluation, not targeting.
8. Evaluate control and four targeting rules at five discount levels (S$1–5). Contextual targets price responsive, mixed and low conversion customers with relative fare index ≥1.15. All offers require availability. Cap discount at 30% of fare, rounded down to cents. Reduce Grab adjusted cost by price weight × effective discount × promotional response multiplier; preserve other costs and noise.
9. Incremental bookings are new Grab selections versus untreated choice; cannibalised bookings are discounted existing Grab selections. Incremental GBV uses undiscounted fare. Net incremental contribution = incremental GBV × (revenue rate − variable cost rate) − platform-funded discounts − delivery costs. ROI = net incremental contribution / total campaign cost; undefined at zero cost.
10. Select highest positive net contribution subject to budget and ROI threshold, breaking ties by lower spend and deterministic scenario order; control remains feasible. Dashboard varies financial assumptions without changing simulated choices.

## Validation and boundaries
Reported UAT covers schemas, probability checks, referential integrity, output reconciliation, upstream preservation and Excel decision tests. These establish functional consistency, not empirical validity. No actual customer, driver, competitor or financial data is used. Real deployment requires calibrated choice models, actual unit economics, randomised holdouts, prospective budget controls and retention measurement. The model deliberately excludes individual driver behaviour and production-level optimisation.
