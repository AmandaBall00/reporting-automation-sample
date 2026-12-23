# Reporting Automation Sample



## The problem

A daily account report arrived as a raw data export. Turning it into something account teams could actually use meant manual cleanup, formatting, and calculations, every single day. Across the week that added up to about 10 hours of manual work.



## What I built

- The raw report is generated automatically at 5 a.m.

- At 8 a.m., an Excel macro formats the export: cleans headers, applies consistent formatting, adds calculated fields, and flags the rows that need attention.

- The finished report is ready for the team with about 2 hours of human time a week, mostly review instead of rework.



## The result

- Manual effort: about 10 hours/week down to about 2 hours/week

- Reduction: 80%, roughly 400 hours a year

- Fewer formatting errors, because the same steps run the same way every day



## In this repo

- sample-data.csv: made-up account data in the shape of a raw export (no real company or client data)

- format-report.bas: the formatting macro, adapted to the sample data



## Notes

This is a sample rebuild for demonstration. It uses fictional data and simplified logic; the production version runs inside my employer's Microsoft 365 environment.[format-report.txt](https://github.com/user-attachments/files/36771325/format-report.txt)

[sample-data.csv](https://github.com/user-attachments/files/36771269/sample-data.csv)
