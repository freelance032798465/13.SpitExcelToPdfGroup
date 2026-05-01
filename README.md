# Split Excel To PDF

A Windows console application that splits an Excel workbook by person and exports individual PDF and Excel files for each person.

## Requirements

- Windows OS
- Microsoft Excel installed (Office Interop is used for export)
- .NET Framework 4.8

## How It Works

1. Place one or more `.xlsx` files in the `Input` folder next to the `.exe`
2. Run `8.SpitExcelToPdf.exe`
3. The program processes every sheet in each workbook:
   - Reads names from **column E** starting at row 3 (rows 1–2 are treated as headers)
   - Groups rows by person using the full name in column E
   - For each person, hides all other rows and exports the visible sheet
4. Output files are saved to `Output\` and the input file is deleted after processing

## Excel File Format

| Column | Content |
|--------|---------|
| A | Data presence check (used to detect end of rows) |
| C | First name |
| D | Last name |
| E | Full name (used for grouping) |

Rows 1 and 2 are always kept visible as headers in every exported file.

## Output Structure

```
Output\
  <excel-filename>\
    <sheet-name>\
      Mr.Firstname Lastname\
        Mr.Firstname Lastname.pdf
        Mr.Firstname Lastname.xlsx
```

## Notes

- Temporary lock files (`~$*.xlsx`) in the Input folder are automatically skipped
- If a person appears on multiple rows, all their rows are included together in their single output file
- The input Excel file is deleted after processing completes successfully
