# fast-formula-parser vs zillionengine@0.2.0 (fast-formula-parser)

Catalogue: Apiary 19.0.0. Pass rate is over parity cases only. Skips: volatile 5. Fails where Apiary's error came from another cell: 0. Fails where both answered an error, but a different one: 0. Fails where the case's own cell matches but its spill does not: 0.
Functions outside Excel's list (0): none. Never-supported functions present: none.
Upstream literal differs from Excel's value in 70 of 1465 annotated parity cases.

| category | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| date | 158 | 155 | 0 | 0 | 0 | 3 | 100.0% |
| engineering | 376 | 373 | 3 | 0 | 0 | 0 | 99.2% |
| information | 58 | 58 | 0 | 0 | 0 | 0 | 100.0% |
| logical | 37 | 37 | 0 | 0 | 0 | 0 | 100.0% |
| math | 272 | 270 | 0 | 0 | 0 | 2 | 100.0% |
| operators | 56 | 56 | 0 | 0 | 0 | 0 | 100.0% |
| reference | 88 | 88 | 0 | 0 | 0 | 0 | 100.0% |
| statistical | 262 | 262 | 0 | 0 | 0 | 0 | 100.0% |
| text | 81 | 81 | 0 | 0 | 0 | 0 | 100.0% |
| trigonometry | 82 | 82 | 0 | 0 | 0 | 0 | 100.0% |
| **total** | 1470 | 1462 | 3 | 0 | 0 | 5 | 99.8% |

| saved by | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| Microsoft Excel 16.0 (20527) | 1470 | 1462 | 3 | 0 | 0 | 5 | 99.8% |
| **total** | 1470 | 1462 | 3 | 0 | 0 | 5 | 99.8% |

## Functions with most non-passing cases

| function | non-pass | statuses | example |
|---|---|---|---|
| BESSELJ | 3 | fail 3 | `engineering.xlsx!AA13` =BESSELJ(1.9, {2,3}) → Excel 0.3299258286697852, Apiary 0.3299257276923872 |
| YEAR | 2 | skip 2 | `date.xlsx!AA103` =YEAR(NOW()) → Excel 2026, Apiary 2026 |
| HOUR | 1 | skip 1 | `date.xlsx!AA104` =HOUR(NOW()) → Excel 18, Apiary 17 |
| RAND | 1 | skip 1 | `math.xlsx!AA200` =RAND() > 0 → Excel true, Apiary true |
| RANDBETWEEN | 1 | skip 1 | `math.xlsx!AA201` =RANDBETWEEN(-1,1) >= -1 → Excel true, Apiary true |
