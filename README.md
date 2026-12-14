# pyrecalc — Recalc

**Evaluate Excel formulas in Python, without Excel — and verify the
workbooks your code generates.**

openpyxl writes formulas but never evaluates them. So every workbook your
pipeline generates has values nobody has checked until a human opens it
in Excel — and if the cached values in the file are stale, the workbook
is *silently wrong*. The existing pure-Python evaluators are fragmented:
`formulas` is EUPL-1.1 copyleft, `pycel` is GPL-3.0, `xlcalculator` has
been inactive for over a year. pyrecalc is the MIT-licensed,
verification-first evaluator.

```python
from pyrecalc import Workbook

wb = Workbook("model.xlsx")
wb.set("Inputs!B3", 0.12)      # plain A1 addressing, no bracket-key strings
print(wb.value("Outputs!C2"))  # -> the computed value, in-process

report = wb.verify()           # every formula cell vs its cached value
print(report.ok, len(report.mismatches))
```

```bash
pyrecalc check model.xlsx      # exit 0 = all cached values match, 1 = mismatch/error
pyrecalc value model.xlsx "Outputs!C2"
```

## What v1 evaluates

- Arithmetic, comparison and concatenation operators, percent, unary minus
- Cell refs (relative and `$`-absolute), sheet-qualified refs
  (`Inputs!B3`, `'My Sheet'!B3`), ranges (`A1:B5`)
- SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, COUNTBLANK, IF, IFS, SWITCH,
  IFERROR, ROUND, ROUNDUP, ROUNDDOWN, INT, MOD, ABS, SQRT, POWER, AND,
  OR, NOT, CONCAT, CONCATENATE, TEXTJOIN, TEXTBEFORE, TEXTAFTER,
  SUBSTITUTE, REPLACE, FIND, SEARCH, EXACT, REPT, LEN, UPPER, LOWER,
  LEFT, RIGHT, MID, TRIM, PROPER, VALUE, TEXT, LARGE, SMALL,
  MEDIAN, PERCENTILE.INC, PERCENTILE.EXC, QUARTILE.INC, QUARTILE.EXC,
  RANK.EQ and RANK.AVG (distribution statistics: PERCENTILE.INC
  interpolates on rank k*(n-1) and PERCENTILE.EXC on k*(n+1), #NUM!
  when the EXC rank falls outside the data; the legacy PERCENTILE,
  QUARTILE and RANK names work as aliases; RANK.EQ gives ties the top
  rank, RANK.AVG the mean rank, and a ranked number missing from the
  range is #N/A),
  DATE, YEAR, MONTH, DAY, EDATE, EOMONTH, WEEKDAY, WEEKNUM,
  ISOWEEKNUM, DAYS, DATEDIF,
  DAYS360 and YEARFRAC (30/360 and actual date-fraction math:
  DAYS360 takes the US/NASD method by default — a 31st and a
  February-last-day start become the 30th — and the European method
  on TRUE, which never moves February's last day; YEARFRAC bases
  0–4, where basis 0/4 are the two 30/360 methods over 360, basis 1
  is actual/actual by calendar-year segments, and a reversed range
  or an out-of-range basis is #NUM!),
  COUPNUM, COUPDAYS, COUPDAYBS, COUPDAYSNC, COUPNCD and COUPPCD
  (bond coupon-date math: coupon dates step back from maturity by
  12/frequency months; basis 1 counts actual days and COUPDAYS is
  the period's actual length, other bases count 30/360 — European
  on basis 4 — with COUPDAYS at 360/frequency; settlement at or
  after maturity, a frequency outside 1/2/4, or a basis outside
  0-4 is #NUM!),
  WEEKNUM / ISOWEEKNUM / DAYS (week numbering: WEEKNUM types 1/2 and
  11-17 count week 1 as the week containing Jan 1 starting on the
  type's weekday, type 21 is the ISO week — the same value
  ISOWEEKNUM returns; an invalid WEEKNUM type is #NUM!, never a
  silent default; DAYS(end, start) is the signed day difference),
  NETWORKDAYS and WORKDAY (Mon–Fri working-day math with an optional
  holidays range; reversed NETWORKDAYS ranges count negative, as in
  Excel), plus NETWORKDAYS.INTL and WORKDAY.INTL (the weekend is an
  explicit argument — a code number 1–7 / 11–17 or a 7-character
  Mon..Sun 0/1 string; an invalid weekend spec is #VALUE!, never a
  silent default), plus DATEVALUE and TIMEVALUE (text-to-serial:
  DATEVALUE takes ISO yyyy-m-d, US m/d/y, d-Mon-y and "Month d, y"
  shapes — a year is always required, because Excel's current-year
  default for a missing year is non-deterministic — and TIMEVALUE
  takes h:mm[:ss] with optional fractional seconds and AM/PM; a
  combined date+time string keeps only the part each function asks
  for, and anything unparseable is #VALUE!, which also closes the
  date/time-string exclusion VALUE has always stated), plus TIME, HOUR, MINUTE and SECOND (TIME builds
  the fraction of the day with overflow rolling forward and wrapping
  at 24h; the readers discard the date part of a serial; a negative
  total or serial is #NUM!) — all over the
  Excel serial; serial 0 = 1899-12-30, so serials >= 61 match Excel's
  displayed dates exactly and serials 1–59 sit one day earlier, the
  fictitious-1900-02-29 gap, stated rather than hidden
- Criteria aggregation: SUMIF, COUNTIF, AVERAGEIF (Excel criteria
  semantics — operator prefixes like `">=20"` and `"<>apple"`, text
  compared case-insensitively), SUMIFS, COUNTIFS, AVERAGEIFS,
  MAXIFS, MINIFS and SUMPRODUCT; IFNA alongside IFERROR
- Lookups: VLOOKUP (exact and approximate), XLOOKUP (exact,
  exact-or-next-smaller/larger, last-to-first search, custom
  if-not-found), INDEX and MATCH — including the INDEX+MATCH
  combination generated workbooks use instead of VLOOKUP — plus
  CHOOSE (lazy: only the chosen branch evaluates) and OFFSET
  (shifted references, single-cell or sized ranges that feed
  aggregates like SUM), plus the reference-shape functions ROW,
  COLUMN, ROWS and COLUMNS (ROW over a range returns one row number
  per row, so SUM(ROW(A1:A3)) works; ROW()/COLUMN() with no argument
  are #VALUE! — pyrecalc has no containing-cell context to answer
  them with, stated rather than faked)
- Excel error values as values — `#DIV/0!`, `#VALUE!`, `#REF!`,
  `#NAME?`, `#N/A` propagate through dependents exactly like Excel;
  circular references are detected and reported (`#CIRC!`), never a hang

## Honest scope

Deterministic evaluation only — no model in the path. Out of scope for
v1, stated plainly: array formulas, defined names, external-workbook
references, DATABASE/CUBE/WEB functions, and XLOOKUP's wildcard match mode.
VALUE parses plain numeric text (signs, thousands separators, %, one
currency symbol, parenthesised negatives) — date/time strings are
#VALUE!; TEXT covers the common numeric formats (fixed decimals,
grouping, %, a $ prefix) and date formats built from yyyy/yy/mmm/mm/dd
tokens over the stored serial.
Dates pass through as the numbers Excel stores.

## Why

The incumbent evaluators together are downloaded ≈5.2M times a month
(pypistats, Nov 2026) despite the copyleft licenses and stalled
maintenance — and a $49 packaged workaround exists just to check
generated workbooks. The wedge pyrecalc serves first is that check:
*does this workbook's own arithmetic agree with the values saved in it?*

## Development

```bash
python -m unittest discover -s tests   # 22 tests, generated-workbook fixtures
```

MIT © Naveen Yalakala
