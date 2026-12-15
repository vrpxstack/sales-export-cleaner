# Sales Export Cleaner

A Python desktop utility that cleans structured sales exports and writes a cleaned workbook plus a row-level validation report.

## Features

- Reads `.xlsx`, `.xlsm`, `.xls`, `.csv`, and `.txt` files.
- Supports UTF-16 tab-delimited ERP text exports, including exports saved with an `.xls` extension.
- Reads genuine binary `.xls` files when an optional reader is installed.
- Preserves transaction rows and writes timestamped output files beside the selected source file.
- Applies configurable classification rules from `Sales_Cleaner_Rules.xlsx`.

## Configure rules

Keep `Sales_Cleaner_Rules.xlsx` beside `sales_cleaner.py`. Edit the yellow cells before running:

- **Settings:** default labels, export invoice prefixes (semicolon-separated), memo document label, and reconciliation tolerance.
- **Party Rules:** customer-name rules for sale classification. Choose Exact, Contains, Starts with, or Regex matching.
- **Nature Rules:** customer-name rules for sale nature.
- **Code Rules:** item-code prefixes and their sale categories.

Rules are applied in ascending priority order. Remove or replace the blank example rows. Do not put confidential customer names or business identifiers in a public copy of the workbook.

## Outputs

For `Sales_Register.xls`, the program creates files similar to:

- `Sales_Register_cleaned_YYYYMMDD_HHMMSS.xlsx`
- `Sales_Register_validation_YYYYMMDD_HHMMSS.xlsx`

The cleaned workbook contains selected source fields plus calculated sale classification, sale type, sale nature, sale category, invoice month, and total tax rate. The validation workbook reports missing required values, numeric issues, duplicate transaction keys, tax checks, and amount reconciliation differences.

## Requirements

Python 3. Install the required packages:

```bash
python -m pip install pandas numpy xlsxwriter openpyxl
```

For genuine binary `.xls` workbooks, install at least one optional reader:

```bash
python -m pip install python-calamine xlrd
```

## Run

1. Place `sales_cleaner.py` and `Sales_Cleaner_Rules.xlsx` in the same folder.
2. Run `python sales_cleaner.py`.
3. Select an export in the file picker.
4. Review both generated workbooks, especially rows marked `Review`.

The input is not overwritten and rows are not automatically deleted. Use a representative, approved sample before relying on results in a reporting process. Sales exports may contain sensitive customer and transaction data; keep them in appropriate storage.

## Source columns

The input must contain the source fields corresponding to the cleaned output, excluding calculated fields. It must also contain `PARTY ORDER NO`, `SO No`, `SO Date`, `PI NO`, and `PI Date` for category rules. Header matching ignores capitalization, spaces, and punctuation.

## License

This project is licensed under the MIT License. See `LICENSE`.

