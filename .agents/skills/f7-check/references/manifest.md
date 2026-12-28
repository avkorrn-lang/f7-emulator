# Generic comparison manifest

Create a JSON manifest in a private working directory. Paths are resolved relative to the manifest. All sources must be provided or authorized; XLSX sources use saved values; XLS sources require xlrd. XLSX outputs are read without editing. Formula results require valid saved values or a separately recalculated copy.

Example:

```json
{
  "sources": {"a": "01.xlsx", "b": "02.xls"},
  "reports": [{
    "file": "report.xlsx",
    "recalculated": "recalc/report.xlsx",
    "cells": [
      {"sheet":"Summary","cell":"B2","expected":{"sum":[{"source":"a","sheet":"Data","cell":"E4"},{"source":"b","sheet":"Data","cell":"E5"}]},"reason":"Count from paired input forms"},
      {"sheet":"Summary","cell":"C2","expected":{"round":[{"percent":[{"source":"a","sheet":"Data","cell":"F4"},{"source":"a","sheet":"Data","cell":"E4"}]},1]},"formula":"=IF(B2=0,0,D2/B2*100)","reason":"Approved percentage"}
    ],
    "exclude": [{"sheet":"Summary","cell":"B6","reason":"Owner confirmed manual entry"}]
  }]
}
```

`expected` can be a JSON numeric value, a source reference `{"source":"id","sheet":"Sheet","cell":"A1"}`, or a safe expression: `sum`, `add`, `sub`, `mul`, `div`, `percent`, `round`. `sum/add` take a nonempty list, `sub/mul/div/percent` take exactly two operands, `round` takes an expression and integer decimal places. `div/percent` fail on zero denominator unless explicitly specified as `{"percent":[...],"zero":0}` (only with a business rule). Rounding uses Python half-even; use an explicit approved tolerance or independent decimal rule for different methods. Default comparison tolerance is 1e-8 absolute, 1e-10 relative; `abs_tol` and `rel_tol` may override per cell, both nonnegative. Do not use broad tolerances to hide a defect. For an exact Excel displayed formula, supply `formula` (string or list of allowed strings); call out absent formula contracts. Expected coordinates must include ALL populated numeric/formula cells unless approved exclusions are listed; do not exclude a cell simply because it failed.

Run:

```bash
python path/to/scripts/check_excel.py manifest.json --output audit.json
```

Requires Python 3 and openpyxl; optionally xlrd for .xls sources. Exit 0 means complete numeric coverage and matching supplied expectations; exit 1 means discrepancies or unverifiable cells; exit 2 means malformed manifest or unreadable workbook. Formula value validation is separate from structural verification (see formula counts). A user-approved exclusion is not counted as a pass. Never accept a workbook with missing source values, uncovered cells, or formula errors. Output contains values and file hashes; keep it private unless authorized.

For source row lookup by label/code, validate uniqueness and construct the exact cell references in this manifest or an independent adapter. A copied result, not a second generator invocation, is needed for arithmetic verification. If Excel or LibreOffice is used for formula evaluation, ensure the copy matches sheet names and numeric/formula coordinates, has no unapproved macros or external workbook links, and don't let the editor overwrite originals.
