# Validation of the initial release

Checked locally on Windows with Python 3.11.9, openpyxl 3.1.5 and defusedxml 0.7.1.

- Installed from this folder into a fresh virtual environment using the README commands.
- All 23 unittest methods passed in that environment.
- Converted `examples/ornek-bordro.xlsx`: 3 data rows, 3 accepted, 0 rejected.
- Converted `examples/hatalari-goster.csv`: 5 data rows, 1 accepted, 4 rejected,
  5 issues. Exit code was 2 as documented.
- Reopened the output independently and inspected its values and rendered all
  three worksheets. Employee IDs stayed text and money cells stayed numeric.
- Imported the desktop interface module and compiled the source successfully.

The graphical interface has not been manually exercised. Remote GitHub Actions
has not run yet. No real employee data, vendor-specific export, official SGK
upload or production workflow was used in these checks. These results describe
this local initial-release validation, not a certification or usage history.
