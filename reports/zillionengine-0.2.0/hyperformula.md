# hyperformula vs zillionengine@0.2.0 (hyperformula)

Catalogue: Apiary 19.0.0. Pass rate is over parity cases only. Skips: excel-lacks-function 241, volatile 10. Fails where Apiary's error came from another cell: 0. Fails where both answered an error, but a different one: 0. Fails where the case's own cell matches but its spill does not: 0.
Functions outside Excel's list (22): ARRAYFORMULA, ARRAY_CONSTRAIN, COUNTUNIQUE, HF.ADD, HF.CONCAT, HF.DIVIDE, HF.EQ, HF.GT, HF.GTE, HF.LT, HF.LTE, HF.MINUS, HF.MULTIPLY, HF.NE, HF.POW, HF.UMINUS, HF.UNARY_PERCENT, HF.UPLUS, INTERVAL, ISBINARY, MAXPOOL, MEDIANPOOL. Never-supported functions present: ARRAY_CONSTRAIN.
Upstream literal differs from Excel's value in 677 of 4491 annotated parity cases.

| category | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| functions | 4166 | 3925 | 0 | 0 | 0 | 241 | 100.0% |
| other | 576 | 566 | 0 | 0 | 0 | 10 | 100.0% |
| **total** | 4742 | 4491 | 0 | 0 | 0 | 251 | 100.0% |

| saved by | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| Microsoft Excel 16.0 (20527) | 4742 | 4491 | 0 | 0 | 0 | 251 | 100.0% |
| **total** | 4742 | 4491 | 0 | 0 | 0 | 251 | 100.0% |

## Functions with most non-passing cases

| function | non-pass | statuses | example |
|---|---|---|---|
| HF.EQ | 17 | skip 17 | `functions/function-hfeq.xlsx!A1` =HF.EQ(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.GT | 17 | skip 17 | `functions/function-hfgt.xlsx!A1` =HF.GT(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.GTE | 17 | skip 17 | `functions/function-hfgte.xlsx!A1` =HF.GTE(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.LT | 17 | skip 17 | `functions/function-hflt.xlsx!A1` =HF.LT(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.LTE | 17 | skip 17 | `functions/function-hflte.xlsx!A1` =HF.LTE(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.NE | 17 | skip 17 | `functions/function-hfne.xlsx!A1` =HF.NE(1) → Excel "#NAME?", Apiary "#NAME?" |
| INTERVAL | 13 | skip 13 | `functions/function-interval.xlsx!B1` =INTERVAL("12/30/2018") → Excel "#NAME?", Apiary "#NAME?" |
| HF.DIVIDE | 12 | skip 12 | `functions/function-hfdivide.xlsx!A1` =HF.DIVIDE(1) → Excel "#NAME?", Apiary "#NAME?" |
| COUNTUNIQUE | 11 | skip 11 | `functions/function-countunique.xlsx!A1` =COUNTUNIQUE() → Excel "#NAME?", Apiary "#NAME?" |
| HF.ADD | 11 | skip 11 | `functions/function-hfadd.xlsx!A1` =HF.ADD(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.MINUS | 11 | skip 11 | `functions/function-hfminus.xlsx!A1` =HF.MINUS(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.MULTIPLY | 11 | skip 11 | `functions/function-hfmultiply.xlsx!A1` =HF.MULTIPLY(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.UMINUS | 11 | skip 11 | `functions/function-hfuminus.xlsx!A1` =HF.UMINUS() → Excel "#NAME?", Apiary "#NAME?" |
| HF.POW | 10 | skip 10 | `functions/function-hfpow.xlsx!A1` =HF.POW(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.UPLUS | 10 | skip 10 | `functions/function-hfuplus.xlsx!A1` =HF.UPLUS() → Excel "#NAME?", Apiary "#NAME?" |
| HF.CONCAT | 9 | skip 9 | `functions/function-hfconcat.xlsx!A1` =HF.CONCAT(1) → Excel "#NAME?", Apiary "#NAME?" |
| HF.UNARY_PERCENT | 9 | skip 9 | `functions/function-hfunary_percent.xlsx!A1` =HF.UNARY_PERCENT() → Excel "#NAME?", Apiary "#NAME?" |
| ISBINARY | 6 | skip 6 | `functions/function-isbinary.xlsx!A1` =ISBINARY("1010") → Excel "#NAME?", Apiary "#NAME?" |
| MAXPOOL | 5 | skip 5 | `other/matrix-plugin.xlsx!A4` =maxpool(A1:F3,3) → Excel "#NAME?", Apiary "#NAME?" |
| MEDIANPOOL | 5 | skip 5 | `other/matrix-plugin.xlsx!A3` =medianpool(A1:F2,2) → Excel "#NAME?", Apiary "#NAME?" |
| ARRAY_CONSTRAIN | 3 | skip 3 | `functions/function-array_constrain.xlsx!A1` =ARRAY_CONSTRAIN(1, 0, 1) → Excel "#NAME?", Apiary "#NAME?" |
| ARRAYFORMULA | 2 | skip 2 | `functions/function-arrayformula.xlsx!A1` =ARRAYFORMULA() → Excel "#NAME?", Apiary "#NAME?" |
| YEAR | 2 | skip 2 | `functions/function-now.xlsx!A1` =YEAR(NOW()) → Excel 2026, Apiary 2026 |
| MONTH | 2 | skip 2 | `functions/function-now.xlsx!A1` =MONTH(NOW()) → Excel 11, Apiary 12 |
| DAY | 2 | skip 2 | `functions/function-now.xlsx!A1` =DAY(NOW()) → Excel 4, Apiary 27 |
