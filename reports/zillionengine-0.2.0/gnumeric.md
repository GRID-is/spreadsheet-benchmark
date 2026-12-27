# gnumeric vs zillionengine@0.2.0 (gnumeric)

Catalogue: Apiary 19.0.0. Pass rate is over parity cases only. Skips: volatile 2, environment 3, excel-read-as-user-function 4. Fails where Apiary's error came from another cell: 0. Fails where both answered an error, but a different one: 0. Fails where the case's own cell matches but its spill does not: 0.
Functions outside Excel's list (0): none. Never-supported functions present: none.
Upstream literal differs from Excel's value in 10 of 945 annotated parity cases.

| category | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| functions | 950 | 944 | 1 | 0 | 0 | 5 | 99.9% |
| overview | 650 | 646 | 0 | 0 | 0 | 4 | 100.0% |
| yalta2008 | 369 | 369 | 0 | 0 | 0 | 0 | 100.0% |
| **total** | 1969 | 1959 | 1 | 0 | 0 | 9 | 99.9% |

| saved by | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| Microsoft Excel 16.0 (20527) | 1969 | 1959 | 1 | 0 | 0 | 9 | 99.9% |
| **total** | 1969 | 1959 | 1 | 0 | 0 | 9 | 99.9% |

## Functions with most non-passing cases

| function | non-pass | statuses | example |
|---|---|---|---|
| INFO | 3 | skip 3 | `functions/infofuns.xls!F29` =INFO("osversion") → Excel "Windows (64-bit) NT 10.00", Apiary "Windows (64-bit) NT 10.00" |
| _XLUDF.MINIFS | 2 | skip 2 | `overview/ifs-funcs.xlsx!B22` =_xludf.MINIFS($C$6:$C$12,$B$6:$B$12,">=2") → Excel "#NAME?", Apiary "#NAME?" |
| _XLUDF.MAXIFS | 2 | skip 2 | `overview/ifs-funcs.xlsx!B30` =_xludf.MAXIFS($C$6:$C$12,$B$6:$B$12,"<>5") → Excel "#NAME?", Apiary "#NAME?" |
| BESSELJ | 1 | fail 1 | `functions/engfuns.xls!D14` =BESSELJ(8,3) → Excel -0.29112524185253685, Apiary -0.2911322070659523 |
| NOW | 1 | skip 1 | `functions/datefuns.xls!B31` =NOW() → Excel 46330.76197175926, Apiary 46383.71807871666 |
| TODAY | 1 | skip 1 | `functions/datefuns.xls!B35` =TODAY() → Excel 46330, Apiary 46383 |
