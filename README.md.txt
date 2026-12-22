# Hospital Emergency Management System

A Python Tkinter data-entry project that stores patient emergency registration
records in the supplied Excel workbook.

## Project files

- `hospital_app.py` — main Tkinter application
- `Hospital_Data.xlsx` — workbook containing the `Emergency` worksheet
- `requirements.txt` — Python package requirement

## Requirements

- Python 3.9 or later
- `openpyxl`

## Setup

1. Extract the project ZIP.
2. Keep `hospital_app.py` and `Hospital_Data.xlsx` in the same folder.
3. Open a terminal in that folder.
4. Install the dependency:

   ```bash
   python -m pip install -r requirements.txt
   ```

5. Run the application:

   ```bash
   python hospital_app.py
   ```

## Excel structure

The `Emergency` worksheet must have these exact headings in row 1:

`SR NO`, `Patient`, `Helper`, `Helper_Contact`, `Patient_Contact`,
`Helper_Relation`, `Admission_Date`, `Admission time`

The application checks the worksheet and headings at startup.

## Notes

- Close the workbook in Microsoft Excel before submitting records.
- Contact fields are validated as 10-digit numbers.
- Date format: `DD-MM-YYYY`.
- Time format: 24-hour `HH:MM`.
- This is an educational prototype. Do not use it for real patient records
  without appropriate security, access control, encryption, audit logging,
  backups, and privacy/legal review.
