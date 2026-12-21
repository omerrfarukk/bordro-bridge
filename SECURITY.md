# Security and privacy

This application performs local file conversion and makes no network requests.
Installing dependencies uses the package registry. The output contains the
employee identifiers, names and amounts of accepted rows and must be protected
like the input. Error sheets use source row numbers and exclude raw cell values.

Do not commit real payroll data. Report problems with synthetic reproductions.
XLSX archives are size-limited and parsed with defusedxml available to openpyxl.
Formula cells are rejected in mapped fields; formulas in unmapped fields are
ignored. No input formulas or macros are executed. Exported text is stored as
Excel text cells. These measures do not make arbitrary files universally safe;
use trusted exports and keep Python and dependencies updated.

This project has no private security reporting channel configured yet. Avoid
posting confidential input or personal information in public GitHub issues.
