# Accounting-Automation-Tally
# Excel to XML Voucher Exporter

This project contains a Python script that reads transaction data from an Excel file and converts it into XML vouchers. The XML structure is designed for voucher-import style workflows where each bank transaction is turned into a corresponding accounting entry using a fixed and predictable input format.

## Overview

The script is built around a simple workflow:
- read transaction rows from an Excel workbook,
- convert each row into a structured dictionary,
- determine whether the bank transaction is a receipt or a payment,
- create the corresponding XML voucher,
- and write all vouchers into one XML file.

The code uses Python's built-in XML tools to create the XML tree and `openpyxl` to read data from the Excel sheet.

## Code structure

The codebase is divided into small functions, each handling one part of the process.

### `pretify(elem)`
This function converts an XML element into a readable, formatted XML string. It is used at the final stage before writing the XML output to file.

### `main_element()`
This function creates the root XML structure. It sets up the `ENVELOPE`, `HEADER`, `BODY`, and `TALLYMESSAGE` sections that serve as the container for all voucher entries.

### `Data(filepath, noOfRows)`
This function reads transaction data from the Excel workbook. It expects a worksheet named `Data`, reads rows from a fixed range, maps the first six columns into named fields, and converts date and amount values into the required string format.

### `Paymentcreation(voucherdata, bankname)`
This function creates one XML voucher for a payment transaction. It is used when money goes out of the bank account.

### `Receiptscreation(voucherdata, bankname)`
This function creates one XML voucher for a receipt transaction. It is used when money comes into the bank account.

### `Entry(NoRows, BankName)`
This is the main controller function. It reads the Excel data, creates the root XML structure, decides which voucher-creation function should be used for each row, appends each voucher to the XML tree, and writes the final XML file.

## Input assumptions

The script works correctly only when the source Excel file follows the expected structure.

### Worksheet assumptions
- The workbook must be an `.xlsx` file.
- The worksheet name must be exactly `Data`.
- Data is expected to begin from row `3`.
- The script reads the first six columns only.

### Column assumptions
The script expects the following columns in this exact order:

| Column | Field name | Meaning |
|--------|------------|---------|
| 1 | Date | Transaction date |
| 2 | Ledger | Counter ledger name |
| 3 | Amount | Transaction amount |
| 4 | Narration | Narration or description |
| 5 | Vtype | Voucher type name |
| 6 | Ttype | Transaction direction |

### Data type assumptions
- The `Date` field must already be a valid Excel date value.
- The `Amount` field must be present and convertible to string.
- The `Ttype` field must contain a valid transaction classification.

## Meaning of `Ttype`

The `Ttype` column tells the script whether the bank transaction should be treated as a receipt or as a payment.

- `Credit` means the amount is a **receipt** or **deposit** in the bank account.
- `Debit` means the amount is a **payment** or **withdrawal** from the bank account.

This interpretation is from the perspective of the bank account:
- money received into the bank account is treated as `Credit`,
- money paid out from the bank account is treated as `Debit`.

The script then uses this value to decide which voucher structure should be created:
- `Credit` -> receipt voucher
- `Debit` -> payment voucher

Any value other than `Credit` or `Debit` is treated as invalid for this workflow and results in a warning message.

## Processing logic

For each transaction row, the script performs the following logic:
1. Read the row from the Excel sheet.
2. Convert the row into a transaction dictionary.
3. Format the date as `YYYYMMDD`.
4. Check the `Ttype` value.
5. If the value is `Credit`, create a receipt voucher.
6. If the value is `Debit`, create a payment voucher.
7. Append the voucher to the XML message body.
8. Write the complete XML file after all rows are processed.

## Design approach

This codebase is intentionally direct and format-specific. It does not attempt to infer structure dynamically or support multiple spreadsheet layouts. Instead, it assumes that the input data has already been cleaned and arranged in the expected format.

This makes the script easy to follow and practical for repetitive internal workflows. It also means that any change in worksheet name, column order, row positions, or transaction labels may require code changes.
