# univer vs zillionengine@0.2.0 (univer)

Catalogue: Apiary 19.0.0. Pass rate is over parity cases only. Skips: volatile 51, excel-lacks-function 282. Fails where Apiary's error came from another cell: 0. Fails where both answered an error, but a different one: 0. Fails where the case's own cell matches but its spill does not: 4.
Functions outside Excel's list (23): ARRAY_CONSTRAIN, AVERAGE.WEIGHTED, COMPARE, CUBE, DIVIDED, EPOCHTODATE, FLATTEN, IMAGE, IMCOTH, IMLOG, IMTANH, ISBETWEEN, ISDATE, ISEMAIL, ISURL, MARGINOFERROR, MINUS, MULTIPLY, NUMBERSTRING, PLUS, REGEXMATCH, ROUNDBANK, TO_DATE. Never-supported functions present: ARRAY_CONSTRAIN, FILTERXML, IMAGE.
Upstream literal differs from Excel's value in 440 of 5523 annotated parity cases.

| category | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| __tests__ | 256 | 175 | 0 | 0 | 0 | 81 | 100.0% |
| array | 11 | 0 | 0 | 0 | 0 | 11 | -% |
| compatibility | 107 | 107 | 0 | 0 | 0 | 0 | 100.0% |
| database | 182 | 182 | 0 | 0 | 0 | 0 | 100.0% |
| date | 378 | 342 | 0 | 1 | 0 | 35 | 99.7% |
| engineering | 572 | 541 | 1 | 0 | 0 | 30 | 99.8% |
| financial | 800 | 800 | 0 | 0 | 0 | 0 | 100.0% |
| information | 156 | 115 | 0 | 0 | 0 | 41 | 100.0% |
| logical | 107 | 106 | 0 | 0 | 0 | 1 | 100.0% |
| lookup | 625 | 615 | 3 | 0 | 0 | 7 | 99.5% |
| math | 788 | 744 | 1 | 0 | 0 | 43 | 99.9% |
| meta | 14 | 0 | 0 | 0 | 0 | 14 | -% |
| statistical | 1303 | 1262 | 0 | 0 | 0 | 41 | 100.0% |
| text | 549 | 520 | 0 | 0 | 0 | 29 | 100.0% |
| web | 8 | 8 | 0 | 0 | 0 | 0 | 100.0% |
| **total** | 5856 | 5517 | 5 | 1 | 0 | 333 | 99.9% |

| saved by | cases | pass | fail | unsupported | error | skip | parity pass rate |
|---|---|---|---|---|---|---|---|
| Microsoft Excel 16.0 (20527) | 5856 | 5517 | 5 | 1 | 0 | 333 | 99.9% |
| **total** | 5856 | 5517 | 5 | 1 | 0 | 333 | 99.9% |

## Functions with most non-passing cases

| function | non-pass | statuses | example |
|---|---|---|---|
| MINUS | 34 | skip 34 | `__tests__/nested-functions.spec.ts.xlsx!Z1` =MINUS(A1,1) → Excel "#NAME?", Apiary "#NAME?" |
| COMPARE | 33 | skip 33 | `__tests__/nested-functions.spec.ts.xlsx!Z1` =COMPARE(A1:A3,999) → Excel "#NAME?", Apiary "#NAME?" |
| TODAY | 28 | skip 28 | `__tests__/nested-functions.spec.ts.xlsx!Z1` =TODAY() → Excel 46330, Apiary 46383 |
| ROUNDBANK | 20 | skip 20 | `math/roundbank.xlsx!Z1` =ROUNDBANK(2.344,2) → Excel "#NAME?", Apiary "#NAME?" |
| PLUS | 19 | skip 19 | `__tests__/nested-functions.spec.ts.xlsx!Z1` =PLUS(A1,1) → Excel "#NAME?", Apiary "#NAME?" |
| EPOCHTODATE | 19 | skip 19 | `date/epochtodate.xlsx!Z1` =EPOCHTODATE(1655906710) → Excel "#NAME?", Apiary "#NAME?" |
| NUMBERSTRING | 16 | skip 16 | `text/numberstring.xlsx!Z1` =NUMBERSTRING(123,1) → Excel "#N/A", Apiary "#NAME?" |
| IMLOG | 14 | skip 14 | `engineering/imlog.xlsx!Z1` =IMLOG("5+12i") → Excel "#NAME?", Apiary "#NAME?" |
| ISDATE | 13 | skip 13 | `information/isdate.xlsx!Z1` =ISDATE("2012-2-2") → Excel "#NAME?", Apiary "#NAME?" |
| RANDARRAY | 13 | skip 13 | `math/randarray.xlsx!Z1` =RANDARRAY() → Excel 0.970600747571545, Apiary 0.08389895486309362 |
| REGEXMATCH | 13 | skip 13 | `text/regexmatch.xlsx!Z1` =REGEXMATCH("abcdefg","c.*f") → Excel "#NAME?", Apiary "#NAME?" |
| ISBETWEEN | 12 | skip 12 | `information/isbetween.xlsx!Z1` =ISBETWEEN(7.9,1.2,12.45) → Excel "#NAME?", Apiary "#NAME?" |
| ARRAY_CONSTRAIN | 9 | skip 9 | `array/array-constrain.xlsx!Z1` =ARRAY_CONSTRAIN(A1:C3,2,2) → Excel "#NAME?", Apiary "#NAME?" |
| TO_DATE | 9 | skip 9 | `date/to-date.xlsx!Z1` =TO_DATE(40826.4375) → Excel "#NAME?", Apiary "#NAME?" |
| ISEMAIL | 9 | skip 9 | `information/isemail.xlsx!Z1` =ISEMAIL("developer@univer.ai") → Excel "#NAME?", Apiary "#NAME?" |
| AVERAGE.WEIGHTED | 9 | skip 9 | `statistical/average-weighted.xlsx!Z1` =AVERAGE.WEIGHTED(1,3,2,4) → Excel "#NAME?", Apiary "#NAME?" |
| MARGINOFERROR | 9 | skip 9 | `statistical/marginoferror.xlsx!Z1` =MARGINOFERROR(A1:B2,0.1) → Excel "#NAME?", Apiary "#NAME?" |
| IMCOTH | 8 | skip 8 | `engineering/imcoth.xlsx!Z1` =IMCOTH("5+12i") → Excel "#NAME?", Apiary "#NAME?" |
| IMTANH | 8 | skip 8 | `engineering/imtanh.xlsx!Z1` =IMTANH("5+12i") → Excel "#NAME?", Apiary "#NAME?" |
| MULTIPLY | 7 | skip 7 | `__tests__/nested-functions.spec.ts.xlsx!Z1` =MULTIPLY(A1:A3,A5:A7) → Excel "#NAME?", Apiary "#NAME?" |
| ISURL | 7 | skip 7 | `information/isurl.xlsx!Z1` =ISURL("univer.ai") → Excel "#NAME?", Apiary "#NAME?" |
| IMAGE | 7 | skip 7 | `lookup/image.xlsx!Z1` =IMAGE(A1) → Excel "#VALUE!", Apiary "#NAME?" |
| RANDBETWEEN | 6 | skip 6 | `math/randbetween.xlsx!Z1` =RANDBETWEEN(1,100) → Excel 42, Apiary 3 |
| NOW | 3 | skip 3 | `date/now.xlsx!Z1` =NOW() → Excel 46330.911217824076, Apiary 46383.72097031931 |
| CUBE | 3 | skip 3 | `meta/cube.xlsx!Z1` =CUBE(A1:B2,A4:A5) → Excel "#NAME?", Apiary "#NAME?" |
