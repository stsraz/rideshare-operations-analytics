# Rideshare Operations Analytics & Decision Support System

A personal operations analytics project for consolidating rideshare data, analyzing earnings and operating patterns, and supporting data-driven driving decisions.

## Why I Built It

Rideshare platforms provide drivers with information needed to manage individual rides and day-to-day work, but I wanted a deeper analytical view of how my operating decisions affected my results.

I wanted to answer questions such as:

- When am I most productive?
- How do different operating hours affect earnings?
- How does geographic positioning influence results?
- How do ride acceptance and destination choices affect performance?
- What do earnings per hour and earnings per mile reveal that individual ride payouts do not?

Rather than rely only on the information presented in the driver platform, I built my own workflow for collecting, consolidating, and analyzing my operating data.

## What I Built

The current version combines ride and compensation information from multiple sources into an Excel-based analytics workflow.

At a high level:

```text
Ride / compensation data
        +
AutoHotkey-assisted portal collection
        |
        v
Excel consolidation and data structuring
        |
        v
Daily and weekly analytical views
        |
        v
Dashboard and decision-support metrics
        |
        v
Operating strategy adjustments
```

The workbook focuses on operational measures including:

- Earnings per hour
- Earnings per mile
- Daily performance
- Weekly performance
- Operating hours
- Geographic positioning
- Ride acceptance
- Destination considerations

The goal is not simply to track historical rides. The system is designed to help turn operating data into decisions.

## Data Collection

Some ride and compensation information comes from exports. I also created an AutoHotkey-assisted workflow for collecting information from the driver portal.

Rather than designing the collection process around mass automated extraction, the AutoHotkey workflow assists with capturing information one ride at a time. The collected information is then used to populate the Excel analytics workflow.

## How I Use the Analysis

The dashboard and analytical views help me evaluate and refine decisions about:

- When to operate
- Where to position geographically
- Which ride opportunities to accept
- How destination choices affect the rest of an operating period
- Whether changes in strategy improve earnings efficiency

This is an actively used system, not an exercise built solely for a portfolio.

## Technology

### Current version

- Microsoft Excel
- Structured tables, formulas, and dashboards
- AutoHotkey
- CSV / structured data workflows
- Microsoft Copilot-assisted development and troubleshooting

### AI-Assisted Development

I use Microsoft Copilot as an iterative development and problem-solving partner during portions of the project, including workflow design, data cleanup, analysis, troubleshooting, and debugging.

AI-generated suggestions are treated as proposals rather than authoritative answers. I test results against the underlying data, challenge assumptions, inspect errors, and refine the implementation until it behaves as intended.

## What This Project Demonstrates

This project demonstrates practical experience with:

- Operational analysis
- Workflow and process design
- Data ingestion and consolidation
- Data cleanup and structuring
- Dashboard and reporting design
- Automation
- Decision support
- Troubleshooting
- Testing and validation
- Iterative system improvement
- AI-assisted development with human validation

## Repository Contents

The public repository is intended to contain portfolio-safe artifacts such as:

```text
rideshare-operations-analytics/
|
|-- README.md
|-- LICENSE
|-- .gitignore
|-- screenshots/
|-- documentation/
|-- sample-data/
`-- workbook/
```

Only sanitized or synthetic demonstration data should be included publicly.

## Privacy and Data Sanitization

The real operating workflow contains data that is not appropriate for public distribution. Public portfolio artifacts are therefore sanitized or replaced with representative synthetic data where necessary.

The public repository should not contain:

- Account identifiers or credentials
- Passenger or customer identifying information
- Sensitive addresses or exact trip details
- Authentication tokens, cookies, passwords, or session information
- Private raw source data

Synthetic data, when used, will be identified as synthetic.

## Current Status

**Version 1** represents the existing Excel and AutoHotkey-assisted analytics workflow.

The immediate portfolio goal is to document the working system clearly enough that another person can understand:

1. the problem being solved,
2. how data enters the workflow,
3. how the information is analyzed,
4. what the dashboard represents,
5. how the output supports decisions, and
6. how results are validated.

## Planned Improvements

Future improvements are intentionally separated from the current capabilities of the project.

### Version 2: Power Query

Planned Power Query work may include:

- Repeatable data ingestion
- Data cleanup and transformation
- Data-type validation
- Null and error handling
- Append / merge workflows
- Refreshable output tables
- Improved validation and exception handling

### Possible later additions

Only where they add genuine value to the project:

- SQL for relational analysis and validation
- Power BI for additional decision-support reporting
- Python for specific file-processing or data-processing needs
- Cross-platform AI development notes using Microsoft Copilot and Claude

These capabilities will be described as current project features only after they are actually implemented.

## Project Philosophy

This project began with an operational question, not a technology choice.

The approach is:

> Understand the problem -> collect the right information -> build the simplest useful system -> test it -> use the results -> improve the system based on real experience.

The goal is not to add technology for its own sake. The goal is to make the information more useful for making better operating decisions.

## Disclaimer

This is an independent personal portfolio project based on my own rideshare operations and analysis. It is not affiliated with, endorsed by, or produced by Uber or any other rideshare platform.

## License

Code and original project materials in this repository are available under the MIT License unless otherwise noted. Third-party data, trademarks, platform content, or other materials remain the property of their respective owners and are not relicensed by this repository.

