# Excel Data Cleanup Project

A sample project showing how I clean a messy client list in Excel. All names and data are fictional.

![Before and after](excel-data-cleanup-before-after.png)

## The problem
A 55-row client list for a cleaning company, with:
- Duplicate records of the same client
- Names in mixed formats (ALL CAPS, last name first, extra spaces)
- Phone numbers written six different ways
- Dates stored as text in five formats
- Rates typed as "$150/mo", "175.00", or "tbd"
- Status, frequency, and service labels spelled many ways (actv, wkly, deep clean)

## What I did
1. Standardized client IDs, so duplicates could be matched
2. Removed 7 duplicate records (Data > Remove Duplicates, matched on Client ID)
3. Fixed names, phones, emails, and cities with formulas (TRIM, PROPER, LOWER, SUBSTITUTE, MID)
4. Built a lookup table and used VLOOKUP to map messy labels to one standard set
5. Converted text dates and rates into real dates and numbers
6. Left missing values blank instead of guessing, and added a Review Flag column that marks them
7. Added dropdown lists, filters, a frozen header row, and conditional formatting

## Result
- 55 rows became 48 unique clients
- 13 records flagged for follow-up because of missing phone, email, or rate

## Tools
Microsoft Excel: formulas, VLOOKUP, Remove Duplicates, Data Validation, conditional formatting

## Files
- `client-list-cleanup.xlsx`: the full workbook with the messy list, the clean list, and the lookup table
- `excel-data-cleanup-before-after.png`: before and after
