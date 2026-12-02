# Rideshare Operations Analytics & Decision Support System

A portfolio-safe Excel/VBA project that converts semi-structured rideshare ride records into validated structured data, imports that data into Excel, reconciles the analytical outputs, and presents summary and dashboard views for operational analysis.

> **Demo-data notice:** The public workbook uses synthetic demonstration rides, locations, and dollar amounts. It does not represent actual trips or earnings.

## Why I Built It

Rideshare platforms provide drivers with information needed to manage individual rides and day-to-day work, but I wanted a deeper analytical view of how operating decisions affect results.

I wanted a system that could move from raw ride information to structured data that supports questions such as:

- How much am I earning overall?
- How much am I earning per mile?
- How much am I earning per hour?
- How does performance vary by pickup location?
- How do earnings accumulate across operating hours?
- Can the underlying ride data be validated and reconciled before I rely on the analysis?

The goal is not simply to store historical rides. The goal is to turn ride-level information into validated, usable decision-support data.

## What I Built

The current demo workbook is organized into five sheets:

1. **Data Creation** - entry point for the workbook's ride-data creation/import workflow.
2. **CSV Data** - contains the structured Excel table `tblRides` plus top-level calculated totals.
3. **Summary** - reconciles key metrics and provides a performance breakdown by synthetic pickup location.
4. **Dashboard** - presents key operating metrics and an hourly earnings trend.
5. **Documentation** - documents the parser, validation rules, rejection handling, reconciliation controls, import behavior, and planned failure tests.

### Current data flow

```text
Semi-structured ride text
        |
        v
ParseDevRidesToCsv (VBA)
        |
        +--> validation / duplicate checks
        |        |
        |        +--> rejected rides -> dev_rejected_rides.csv
        |
        v
valid rides -> dev_parsed_rides.csv
        |
        v
ImportRidesToTable (VBA)
        |
        v
Excel table: tblRides
        |
        +--> Summary / reconciliation
        |
        v
Dashboard / decision-support views
```

## Structured Ride Data

The imported `tblRides` table contains 17 fields:

- `RideDatetime`
- `ScrapedAt`
- `RideType`
- `UpfrontFare`
- `Earnings`
- `Tip`
- `RiderPayment`
- `UberServiceFee`
- `InsuranceFees`
- `RiderFareBeforePromo`
- `DurationMinutes`
- `DistanceMiles`
- `PickupAddress`
- `DropoffAddress`
- `PointsEarned`
- `Canceled`
- `Notes`

The demo workbook currently contains 20 synthetic ride rows in `tblRides`.

## Parsing and Validation

The VBA parser `ParseDevRidesToCsv` reads ride blocks from `dev_rides.txt`, validates them, skips duplicates, appends valid records to `dev_parsed_rides.csv`, and writes rejected records to `dev_rejected_rides.csv`.

### Rejection checks documented in the workbook

For non-canceled rides, the parser checks items including:

- Recognizable ride header
- Readable ride date and time
- Ride date is not in the future
- Ride date is not before 2015
- Ride type is present
- Required monetary fields are present
- Monetary values are not negative
- Earnings reconcile to upfront fare plus tip within $0.01
- Rider total reconciles to upfront fare plus Uber service fee plus insurance/other fees within $0.01

Canceled rides follow a reduced validation path and, when accepted, carry no earnings, miles, or time into the totals.

### Warning-only checks

Some unusual values are retained rather than rejected. The workbook documents warning conditions for:

- Missing, zero, or unusually long duration
- Missing, zero, or unusually long distance
- Implied speed over 100 mph
- Missing pickup or dropoff
- Invalid points values

Warnings are stored in the `Notes` field. The synthetic sample currently includes two records with implied-speed warnings, demonstrating that warning path without rejecting the rides.

### Duplicate handling

Ride date/time to the second is used as the duplicate key. A duplicate is skipped rather than rejected.

The documented run identity is:

```text
Found = Added + Already in CSV / repeated + Rejected
```

This gives the parser a simple reconciliation control for every run.

## CSV Import and Failure Handling

`ImportRidesToTable` reads the parsed CSV, checks the header and field count, then rebuilds `tblRides` on the **CSV Data** sheet.

The import stops without replacing the existing table if:

- The parsed CSV is missing
- The CSV header is unexpected
- A CSV row does not contain the expected 17 fields

The parser also stops without changes when its existing CSV has a different header or when required CSV files are open in Excel.

## Current Analysis

The workbook calculates these primary metrics from `tblRides`:

| Metric | Current synthetic demo value |
|---|---:|
| Ride count | 20 |
| Total earnings | $523.41 |
| Total miles | 293.47 |
| Average earnings per ride | $26.17 |
| Earnings per mile | $1.78 |
| Earnings per hour | $69.70 |

These values are generated from synthetic demonstration data and should not be interpreted as real rideshare performance.

## Summary and Reconciliation

The **Summary** sheet does more than display totals. It independently cross-checks seven key values against direct cells from the **CSV Data** sheet:

- Ride count
- Total earnings
- Total miles
- Total time
- Average earnings per ride
- Earnings per mile
- Earnings per hour

The sheet reports `OK` when the structured-table calculation and direct-cell calculation agree within the workbook's defined tolerance.

The current workbook reports that all seven summary values reconcile.

### Pickup-location analysis

The Summary sheet also groups the synthetic rides by `PickupAddress` and calculates:

- Ride count
- Earnings
- Miles
- Time
- Earnings per ride
- Earnings per mile
- Earnings per hour
- Share of total earnings

In the current synthetic dataset, five synthetic pickup locations are represented with four rides each. The workbook verifies that the location rows add back to the overall totals.

## Dashboard

The **Dashboard** sheet currently presents:

- Ride count
- Total earnings
- Total miles
- Earnings per mile
- Earnings per hour
- Hourly ride counts
- Cumulative earnings by hour
- Earnings generated within each hour

The dashboard includes an hourly reconciliation check confirming that hourly earnings add up to the total earnings shown in the workbook.

The dashboard is explicitly labeled as synthetic demonstration data.

## AI-Assisted Development

I use Microsoft Copilot as an iterative development and problem-solving partner during portions of this project, including workflow design, VBA development/debugging, analysis, troubleshooting, documentation, and validation.

AI-generated suggestions are treated as proposals rather than authoritative answers. I test results against the workbook behavior and source data, challenge assumptions, inspect failures, and refine the implementation until it behaves as intended.

## What This Project Demonstrates

- Excel/VBA automation
- Semi-structured text parsing
- CSV generation and import
- Structured Excel tables
- Data validation and rejection handling
- Duplicate detection
- Warning and exception handling
- Data reconciliation
- Operational metrics
- Location-based performance analysis
- Dashboard/reporting design
- Workflow documentation
- Testing-oriented system design
- AI-assisted development with human validation

## Repository Contents

Suggested public repository structure:

```text
rideshare-operations-analytics/
|
|-- README.md
|-- LICENSE
|-- .gitignore
|
|-- src/
|   `-- RideParser.bas
|
|-- sample-data/
|   |-- synthetic_rides_20.txt
|   |-- dev_parsed_rides.csv
|   `-- dev_rejected_rides.csv
|
|-- workbook/
|   `-- Rideshare Analytics Demo.xlsm
|
|-- screenshots/
|   |-- dashboard-overview.png
|   `-- summary-and-validation.png
|
`-- documentation/
    `-- validation.md
```

Only sanitized or synthetic demonstration data should be included publicly.

## Privacy and Data Sanitization

The public portfolio version is designed to avoid publishing real rideshare-trip information.

The repository should not contain:

- Account identifiers or credentials
- Passenger or customer identifying information
- Real pickup/dropoff addresses or sensitive trip details
- Authentication tokens, cookies, passwords, or session information
- Private raw source data

Synthetic records should remain clearly identified as synthetic.

## Current Status

The current demo workbook now includes:

- A VBA text-to-CSV parsing workflow
- Validation and rejection handling
- Duplicate handling
- Structured CSV-to-Excel import
- `tblRides` as the central ride table
- Summary metrics with reconciliation checks
- Pickup-location analysis
- A dashboard with an hourly earnings trend and reconciliation check
- In-workbook technical documentation

The workbook's **Documentation** sheet also includes a deliberate-failure test plan. In the attached workbook, those tests are still marked **Not run**, so they should not yet be represented as completed testing in the public portfolio.

## Planned Improvements

Future improvements are intentionally separated from current capabilities.

### Version 2: Power Query

Potential Power Query work includes:

- Repeatable data ingestion
- Data cleanup and transformation
- Data-type validation
- Null/error handling
- Append / merge workflows
- Refreshable output tables
- Additional validation and exception handling

### Possible later additions

Only where they add genuine value:

- SQL for relational analysis and validation
- Power BI for additional decision-support reporting
- Python for specific file-processing or data-processing needs
- Cross-platform AI development notes using Microsoft Copilot and Claude

These capabilities should be described as current features only after they are actually implemented.

## Project Philosophy

This project began with an operational question, not a technology choice.

> Understand the problem -> collect the right information -> structure and validate the data -> analyze it -> verify the output -> make the information useful for decisions -> improve the system based on real use.

The goal is not to add technology for its own sake. The goal is to build a trustworthy workflow that turns messy operating information into something useful.

## Disclaimer

This is an independent personal portfolio project based on rideshare operations and analysis. It is not affiliated with, endorsed by, or produced by Uber or any other rideshare platform.

## License

Code and original project materials in this repository are available under the MIT License unless otherwise noted. Third-party data, trademarks, platform content, or other materials remain the property of their respective owners and are not relicensed by this repository.
