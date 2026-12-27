# Reporting Automation Sample

## The problem
A daily order report arrived as a raw Salesforce export for the current week. Turning it into something account teams could actually use meant manual cleanup, formatting, roster lookups, and counts, every single day. Across the week that added up to about 10 hours of manual work.

## What I built
- Salesforce generates the order report at 5 a.m.
- Power Automate saves the report to an incoming folder.
- At 8 a.m., a scheduled task opens Excel and runs a VBA macro.
- The macro finds the real header row, cleans Salesforce headers, looks up each employee's class from a roster, sorts by employee, adds count rows and a grand count, formats the report, saves it to a processed folder, and archives the raw CSV.

## The result
- Manual effort: about 10 hours/week down to about 2 hours/week
- Reduction: 80%, roughly 400 hours a year
- Fewer formatting errors, because the same steps run the same way every day

## In this repo
- `daily-order-report-sample.bas`: cleaned sample of the daily macro, with made-up names and paths
- `sample-data.csv`: made-up account data in the shape of a raw export
- `format-report.bas`: smaller formatting macro sample

## Notes
Sample rebuild for demonstration. Fictional names, paths, and data only. No real company, client, or personal data.
