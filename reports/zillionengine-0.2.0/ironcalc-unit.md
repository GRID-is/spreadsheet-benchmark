# ironcalc-unit vs zillionengine@0.2.0 (ironcalc-unit)

Catalogue: Apiary 19.0.0. Pass rate is over parity cases only. Skips: excel-unstable 5, excel-lacks-function 2, volatile 14, volatile-precedent 1. Fails where Apiary's error came from another cell: 0. Fails where both answered an error, but a different one: 0. Fails where the case's own cell matches but its spill does not: 0.
Functions outside Excel's list (1): ECMA.CEILING. Never-supported functions present: none.
Upstream literal differs from Excel's value in 277 of 1767 annotated parity cases.

| category | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| array_formulas | 4 | 4 | 0 | 0 | 0 | 0 | 100.0% |
| dynamic_evaluation | 73 | 70 | 3 | 0 | 0 | 0 | 95.9% |
| engineering | 102 | 102 | 0 | 0 | 0 | 0 | 100.0% |
| general | 1128 | 1103 | 3 | 0 | 0 | 22 | 99.7% |
| logical | 47 | 47 | 0 | 0 | 0 | 0 | 100.0% |
| lookup_and_reference | 132 | 132 | 0 | 0 | 0 | 0 | 100.0% |
| mathematical | 31 | 31 | 0 | 0 | 0 | 0 | 100.0% |
| statistical | 272 | 272 | 0 | 0 | 0 | 0 | 100.0% |
| **total** | 1789 | 1761 | 6 | 0 | 0 | 22 | 99.7% |

| saved by | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| Microsoft Excel 16.0 (20527) | 1789 | 1761 | 6 | 0 | 0 | 22 | 99.7% |
| **total** | 1789 | 1761 | 6 | 0 | 0 | 22 | 99.7% |

## Functions with most non-passing cases

| function | non-pass | statuses | example |
|---|---|---|---|
| RANDARRAY | 9 | skip 9 | `general/fn_randarray.xlsx!A1` =RANDARRAY(1,1,10,5) → Excel "#VALUE!", Apiary "#VALUE!" |
| WEEKNUM | 5 | skip 5 | `general/date_and_time.xlsx!A3` =WEEKNUM(46023, 34903) → Excel "#NUM!", Apiary "#NUM!" |
| SEQUENCE | 3 | fail 3 | `dynamic_evaluation/bug_hunt.xlsx!A2` =SEQUENCE(1,2) → Excel "#SPILL!", Apiary 1 |
| TODAY | 3 | skip 3 | `general/today.xlsx!A1` =TODAY() → Excel 46330, Apiary 46383 |
| ECMA.CEILING | 2 | skip 2 | `general/ecma_ceiling.xlsx!A1` =ECMA.CEILING(4.3,2) → Excel 6, Apiary 6 |
| LET | 2 | fail 2 | `general/fn_lambda.xlsx!A1` =LET(x, 1, y, LAMBDA(a,b, a + b), y(x, 22)) → Excel "#NAME?", Apiary 23 |
| NOW | 2 | skip 2 | `general/today.xlsx!A2` =NOW() → Excel 46330.77078611111, Apiary 46383.719960754854 |
| FORECAST.ETS.STAT | 1 | fail 1 | `general/fn_depreciation.xlsx!A4` =FORECAST.ETS.STAT({1,2,3}, {1,2,3}, 1) → Excel 0.9, Apiary 0.05 |
| TEXT | 1 | skip 1 | `general/today.xlsx!A2` =TEXT(A1, "yyyy/m/d") → Excel "2026/11/4", Apiary "2026/12/27" |
