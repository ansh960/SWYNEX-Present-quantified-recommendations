# SWYNEX Retail Profitability | Task 04

A fictional retail analysis for the Data Analyst Internship practice task.

## Files
- retail-sales-raw.csv and data-dictionary.csv: supplied synthetic input and definitions
- retail-sales-clean.csv: validated, normalized working data
- decision-memo.pdf / decision-memo.md: decision and ranked scenarios
- presentation.pptx: six-slide summary
- validation.csv: expected and observed test results
- results.json: calculation outputs
- build_recommendations.py: reproducible analysis and artifact builder

## Reproduce
Use Python 3 and install python-pptx (pip install python-pptx). From this folder run
python build_recommendations.py
The script regenerates outputs from the included raw CSV.

## Workflow
Normalize category whitespace and capitalization. Group by order ID, retain one identical record per ID, and quarantine conflicting IDs. Reject missing fields, invalid dates, nonpositive quantities or prices, negative costs and invalid return flags. Of 525 rows, 25 duplicate rows, 8 missing-input rows and 9 constraint-violation rows were excluded. The remaining 483 orders were analyzed.

Retained revenue = sum(quantity * unit_price) for non-returned orders.
Retained cost = sum(quantity * unit_cost) for non-returned orders.
Gross profit = retained revenue - retained cost. Margin = gross profit / retained revenue.
Returned gross profit = sum(quantity * (unit_price - unit_cost)) for returned orders.

## Scenarios
1. Prevent 25% of returns: 25% of returned gross profit = 5,141.80.
2. Raise Home prices 2%: 2% of retained Home revenue = 3,809.00.
3. Reduce Home unit costs 3%: 3% of retained Home cost = 3,655.31.

Amounts are in unspecified currency units. These are independent illustrative scenarios, with constant volume and no implementation costs. They are not forecasts and should not be added. Returned orders are excluded from retained results. Validate demand, quality, return handling costs and feasibility in a pilot.

## Validation
The script runs normal, empty and negative-quantity cases through validate(). See validation.csv for observed results. The case data are fictional.
