# ironcalc vs zillionengine@0.2.0 (ironcalc)

Catalogue: Apiary 19.0.0. Pass rate is over parity cases only. Skips: volatile 2, excel-lacks-function 9. Fails where Apiary's error came from another cell: 0. Fails where both answered an error, but a different one: 0. Fails where the case's own cell matches but its spill does not: 0.
Functions outside Excel's list (5): COUNTWORDS, GELU, HELLO, TEMPERATURE, XYZ. Never-supported functions present: none.

| category | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| (root) | 708 | 708 | 0 | 0 | 0 | 0 | 100.0% |
| DATABASE | 566 | 566 | 0 | 0 | 0 | 0 | 100.0% |
| DATE_AND_TIME | 2623 | 2620 | 0 | 0 | 0 | 3 | 100.0% |
| ENGINEERING | 2976 | 2976 | 0 | 0 | 0 | 0 | 100.0% |
| FINANCIAL | 3086 | 3086 | 0 | 0 | 0 | 0 | 100.0% |
| INFORMATION | 409 | 409 | 0 | 0 | 0 | 0 | 100.0% |
| LOGICAL | 533 | 527 | 0 | 0 | 0 | 6 | 100.0% |
| LOOKUP_AND_REFERENCE | 1047 | 1047 | 0 | 0 | 0 | 0 | 100.0% |
| MATH_AND_TRIGONOMETRY | 56100 | 56098 | 0 | 0 | 0 | 2 | 100.0% |
| STATISTICAL | 3184 | 3184 | 0 | 0 | 0 | 0 | 100.0% |
| TEXT | 1457 | 1457 | 0 | 0 | 0 | 0 | 100.0% |
| **total** | 72689 | 72678 | 0 | 0 | 0 | 11 | 100.0% |

| saved by | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| Microsoft Excel 16.0 (20527) | 72689 | 72678 | 0 | 0 | 0 | 11 | 100.0% |
| **total** | 72689 | 72678 | 0 | 0 | 0 | 11 | 100.0% |

## Functions with most non-passing cases

| function | non-pass | statuses | example |
|---|---|---|---|
| TEMPERATURE | 4 | skip 4 | `LOGICAL/LAMBDA.xlsx!B6` =Temperature(A6) → Excel 37.77777777777778, Apiary 37.77777777777778 |
| GELU | 2 | skip 2 | `MATH_AND_TRIGONOMETRY/POWER.xlsx!A3` =gelu(A1:C1) → Excel 0.8411919906082768, Apiary 0.8411919906082768 |
| NOW | 1 | skip 1 | `DATE_AND_TIME/NOW_TODAY.xlsx!A2` =NOW() → Excel 46330.771844097224, Apiary 46383.71872206297 |
| TODAY | 1 | skip 1 | `DATE_AND_TIME/NOW_TODAY.xlsx!B2` =TODAY() → Excel 46330, Apiary 46383 |
| HELLO | 1 | skip 1 | `DATE_AND_TIME/TIME_HOUR_MINUTE_SECOND.xlsx!C21` =hello() → Excel "#NAME?", Apiary "#NAME?" |
| XYZ | 1 | skip 1 | `LOGICAL/IFERROR.xlsx!E20` =XYZ(1) → Excel "#NAME?", Apiary "#NAME?" |
| COUNTWORDS | 1 | skip 1 | `LOGICAL/LAMBDA.xlsx!F2` =CountWords(F1) → Excel 9, Apiary 9 |
