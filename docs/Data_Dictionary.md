# Data dictionary — table-level overview

| Table | Grain / rows in reported run | Key and principal fields |
|---|---|---|
| tblAssumptions | Parameter / 159 | Parameter_ID; Category, Parameter, Value, Unit, Source |
| tblCustomers | Customer / 1,000 | Customer_ID; segment, sensitivities, brand, frequency, informal consideration, tenure, membership |
| tblZones | Zone / 26 | Zone_Code; region, zone, coordinates |
| tblLocationWeights | Zone / 26 | Zone_Code; relative weights by location type |
| tblLocations | Zone/type / 251 | Location_ID; region, zone, type, coordinates, selection weight |
| tblCustomerTravelProfiles | Customer / 1,000 | Customer_ID; employment, schedule, home/work/education and preferred location IDs |
| tblJourneyPurposes | Purpose / 14 | Purpose_ID; name and description |
| tblPurposeWeights | Purpose / 14 | Purpose_ID; probabilities by employment |
| tblUrgencyWeights | Purpose / 14 | Purpose_ID; urgent, routine, flexible probabilities |
| tblPurposeTimeWeights | Purpose/day type / 28 | Purpose_ID + Day_Type; relative time-band weights |
| tblRideOpportunities | Opportunity / 30,342 | Opportunity_ID; Customer_ID, date, phase, purpose, urgency, hour, pickup/dropoff, distance km, duration minutes |
| tblMarketplaceConditions | Region/date/hour / 10,800 | Marketplace_ID; date, region, hour, demand/supply indices, pressure |
| tblPlatformQuotations | Opportunity/platform / 91,026 | Quotation_ID; Opportunity_ID, Marketplace_ID, platform, fare components, availability, ETA minutes |
| tblCustomerDecisions | Opportunity / 30,342 | Opportunity_ID; eligibility, generalised/adjusted costs, noise, selected alternative, fare, ETA, Grab conversion |
| tblBehaviouralSegmentation | Customer / 1,000 | Customer_ID; baseline quote/booking counts, conversion, recency, GBV, fare/ETA response gaps, segment |
| tblPromotionExperiment | Control opportunity / 10,194 | Scenario_ID + Opportunity_ID; offer, discount, baseline/promoted choice, incremental/cannibalised booking, financial outcomes |
| Full promotion CSV | Scenario/opportunity / 214,074 | Same 26 fields as tblPromotionExperiment; all 21 scenarios |
| tblPromotionROI | Scenario / 21 | Scenario_ID; strategy, discount, offers, bookings, capture, GBV, contribution, cost, ROI, feasibility, rank, recommendation |

Currency is SGD; rates are fractions unless labelled percentage points; time is minutes unless stated. Blank ETA means unavailable; blank response gap means insufficient evidence; blank ROI means zero campaign cost. Latent customer traits, actual journey purpose/urgency, competitor quotes and counterfactual choices are synthetic ground truth, not permissible targeting features. This is a table-level guide; exact field headers and types are in the workbook and scripts.
