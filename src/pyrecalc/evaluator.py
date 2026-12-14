"""Evaluate parsed formulas against a cell-value resolver.

The resolver is supplied by the Workbook: ``resolve(sheet, ref)`` returns a
cell's value (a literal, or the recursively evaluated formula result) and
``resolve_range(sheet, start, end)`` returns a flat list of values.
"""

from __future__ import annotations

import math
import re
from typing import Callable, Iterable

from .errors import CIRC, DIV0, NA, NAME, NUM, REF, VALUE, ExcelError

Resolver = Callable[[str | None, str], object]
RangeResolver = Callable[[str | None, str, str], list]

_CELL_SPLIT = re.compile(r"^([A-Z]+)(\d+)$")


def col_to_num(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def split_ref(ref: str) -> tuple[int, int]:
    m = _CELL_SPLIT.match(ref)
    assert m is not None
    return col_to_num(m.group(1)), int(m.group(2))


def num_to_col(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def iter_range(start: str, end: str) -> Iterable[str]:
    c1, r1 = split_ref(start)
    c2, r2 = split_ref(end)
    for r in range(min(r1, r2), max(r1, r2) + 1):
        for c in range(min(c1, c2), max(c1, c2) + 1):
            yield f"{num_to_col(c)}{r}"


def _is_num(v: object) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _to_num(v: object) -> object:
    """Coerce a scalar the way Excel arithmetic does, or an ExcelError."""
    if isinstance(v, ExcelError):
        return v
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if _is_num(v):
        return float(v)  # type: ignore[arg-type]
    if isinstance(v, str):
        try:
            return float(v.strip())
        except ValueError:
            return VALUE
    return VALUE


def _to_text(v: object) -> object:
    if isinstance(v, ExcelError):
        return v
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if _is_num(v):
        f = float(v)  # type: ignore[arg-type]
        return str(int(f)) if f == int(f) else repr(f)
    return str(v)


def _criteria_match(value: object, criteria: object) -> bool:
    """Excel criteria semantics: an optional comparison operator prefix
    (``>=10``, ``<>x``, ``=foo``) or a plain value compared for equality
    (numbers numerically, text case-insensitively)."""
    if isinstance(criteria, ExcelError):
        return False
    op, target = "=", criteria
    if isinstance(criteria, str):
        for prefix in ("<>", "<=", ">=", "<", ">", "="):
            if criteria.startswith(prefix):
                op, target = prefix, criteria[len(prefix):]
                break
        if isinstance(target, str):
            try:
                target = float(target)
            except ValueError:
                pass
    if _is_num(value) and _is_num(target):
        a, b = float(value), float(target)  # type: ignore[arg-type]
        return {"=": a == b, "<>": a != b, "<": a < b,
                "<=": a <= b, ">": a > b, ">=": a >= b}[op]
    if op in ("=", "<>"):
        eq = (value is None and target in ("", None)) or (
            isinstance(value, str) and isinstance(target, str)
            and value.casefold() == target.casefold()) or value == target
        return eq if op == "=" else not eq
    return False


def _range_width(node) -> int | None:
    """Column count of a range/ref AST node, or None for anything else."""
    if node[0] == "range":
        c1, _ = split_ref(node[2])
        c2, _ = split_ref(node[3])
        return abs(c2 - c1) + 1
    if node[0] == "ref":
        return 1
    return None


def _lookup_cmp(value: object, target: object) -> int | None:
    """-1/0/1 comparison for approximate lookups, or None if the pair is
    not comparable (mixed types never match in an approximate scan)."""
    if _is_num(value) and _is_num(target):
        a, b = float(value), float(target)  # type: ignore[arg-type]
    elif isinstance(value, str) and isinstance(target, str):
        a, b = value.casefold(), target.casefold()
    else:
        return None
    return (a > b) - (a < b)  # type: ignore[operator]


def _flatten(args: list) -> list:
    out: list = []
    for a in args:
        if isinstance(a, list):
            out.extend(a)
        else:
            out.append(a)
    return out


_VALUE_NUM_RE = re.compile(
    r"^(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?(?:[eE][+-]?\d+)?$"
    r"|^\.\d+(?:[eE][+-]?\d+)?$")

_MONTHS_FULL = ["January", "February", "March", "April", "May", "June",
                "July", "August", "September", "October", "November",
                "December"]
_MONTHS_ABBR = [m[:3] for m in _MONTHS_FULL]


def _value_from_text(v: object) -> object:
    """VALUE(text): parse a number out of text the way Excel does for
    plain numeric strings — optional sign, thousands separators, a
    trailing % (divided by 100), one leading currency symbol
    ($ € £ ¥), and parentheses for negatives. Date/time strings are
    out of scope here and return #VALUE! (DATEVALUE / TIMEVALUE own
    those), as does any other text."""
    if _is_num(v):
        return float(v)  # type: ignore[arg-type]
    if not isinstance(v, str):
        return VALUE
    s = v.strip()
    if not s:
        return VALUE
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1].strip()
    pct = s.endswith("%")
    if pct:
        s = s[:-1].strip()
    if s[:1] in "$€£¥":
        s = s[1:].strip()
    sign = -1.0 if neg else 1.0
    if s[:1] in "+-":
        if s[0] == "-":
            sign = -sign
        s = s[1:]
    if not _VALUE_NUM_RE.match(s):
        return VALUE
    out = float(s.replace(",", "")) * sign
    return out / 100.0 if pct else out


def _round_half_away(x: float, places: int) -> float:
    factor = 10.0 ** places
    return math.floor(abs(x) * factor + 0.5) / factor * (1 if x >= 0 else -1)


# Excel serial convention (shared with TEXT): serial 0 = 1899-12-30, so
# serials >= 61 land on exactly the dates Excel shows; serials 1..59 sit
# one day before Excel's display because Excel counts a fictitious
# 1900-02-29. The convention is stated, not hidden.
import datetime as _date_dt

_EPOCH = _date_dt.date(1899, 12, 30)


def _serial_to_date(v: object) -> object:
    """Serial -> date, or an ExcelError (#NUM! when negative)."""
    if not _is_num(v):
        return VALUE
    n = int(float(v))  # type: ignore[arg-type]
    if n < 0:
        return NUM
    try:
        return _EPOCH + _date_dt.timedelta(days=n)
    except OverflowError:
        return NUM


def _date_to_serial(d: "_date_dt.date") -> float:
    return float((d - _EPOCH).days)


def _shift_months(d: "_date_dt.date", months: int) -> "_date_dt.date":
    """Shift a date by whole months, clamping the day to the target
    month's last day (the EDATE/EOMONTH rule)."""
    total = (d.year * 12 + (d.month - 1)) + months
    y, m = divmod(total, 12)
    m += 1
    if m == 12:
        nxt = _date_dt.date(y + 1, 1, 1)
    else:
        nxt = _date_dt.date(y, m + 1, 1)
    last = (nxt - _date_dt.timedelta(days=1)).day
    return _date_dt.date(y, m, min(d.day, last))


def _datedif(a: "_date_dt.date", b: "_date_dt.date", unit: str) -> object:
    """DATEDIF units Y / M / D / YM / YD / MD (Excel semantics)."""
    if b < a:
        return NUM
    u = unit.upper()
    if u == "D":
        return float((b - a).days)
    years = b.year - a.year - (1 if (b.month, b.day) < (a.month, a.day) else 0)
    if u == "Y":
        return float(years)
    months_total = (b.year - a.year) * 12 + (b.month - a.month) \
        - (1 if b.day < a.day else 0)
    if u == "M":
        return float(months_total)
    if u == "YM":
        return float(months_total - years * 12)
    if u == "YD":
        anchor = _shift_months(a, years * 12)
        if anchor > b:  # Feb-29 anchor clamped past b in a non-leap year
            years -= 1
            anchor = _shift_months(a, years * 12)
        return float((b - anchor).days)
    if u == "MD":
        anchor = _shift_months(a, months_total)
        return float((b - anchor).days)
    return VALUE


def _weeknum(d: "_date_dt.date", rtype: int) -> object:
    """WEEKNUM (Excel semantics). Types 1/2 and 11-17: week 1 is the
    week containing Jan 1, weeks start on the type's day (1 = Sunday,
    2/11 = Monday, 12 = Tuesday, ..., 17 = Sunday). Type 21 is the ISO
    week (same as ISOWEEKNUM). Any other type is #NUM!."""
    if rtype == 21:
        return float(d.isocalendar()[1])
    starts = {1: 6, 2: 0, 11: 0, 12: 1, 13: 2, 14: 3, 15: 4, 16: 5, 17: 6}
    # start weekday in Mon=0..Sun=6 form
    if rtype not in starts:
        return NUM
    start = starts[rtype]
    jan1 = _date_dt.date(d.year, 1, 1)
    offset = (jan1.weekday() - start) % 7
    doy = (d - jan1).days
    return float((doy + offset) // 7 + 1)


def _is_feb_last(d: "_date_dt.date") -> bool:
    return d.month == 2 and (d + _date_dt.timedelta(days=1)).month == 3


def _days360(a: "_date_dt.date", b: "_date_dt.date",
             european: bool = False) -> float:
    """DAYS360: days between two dates on a 30/360 calendar.
    US (NASD) method by default: a 31st becomes the 30th; a start on
    February's last day becomes the 30th; an end on the 31st becomes
    the 30th when the (adjusted) start is the 30th/31st, otherwise the
    1st of the next month; an end on February's last day stays unless
    the start is also February's last day, when it becomes the 30th.
    European method: a 31st becomes the 30th and February's last day
    is never moved."""
    d1, d2 = a.day, b.day
    m1, y1, m2, y2 = a.month, a.year, b.month, b.year
    if european:
        d1 = min(d1, 30)
        d2 = min(d2, 30)
    else:
        start_feb_last = _is_feb_last(a)
        if d1 == 31 or start_feb_last:
            d1 = 30
        if _is_feb_last(b) and start_feb_last:
            d2 = 30
        elif d2 == 31:
            if d1 < 30:
                d2 = 1
                m2 += 1
                if m2 == 13:
                    m2, y2 = 1, y2 + 1
            else:
                d2 = 30
    return float((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1))


def _yearfrac(a: "_date_dt.date", b: "_date_dt.date",
              basis: int) -> object:
    """YEARFRAC bases 0-4 (Excel semantics). Basis 1 is actual/actual
    computed by calendar-year segments (each segment's days over that
    year's length), which matches Excel for single-year spans and
    stays exact across year boundaries."""
    if b < a:
        return NUM
    if basis == 0:
        return _days360(a, b) / 360.0
    if basis == 4:
        return _days360(a, b, european=True) / 360.0
    actual = float((b - a).days)
    if basis == 2:
        return actual / 360.0
    if basis == 3:
        return actual / 365.0
    if basis == 1:
        total = 0.0
        d = a
        while d < b:
            nxt = min(b, _date_dt.date(d.year + 1, 1, 1))
            year_days = (_date_dt.date(d.year + 1, 1, 1)
                         - _date_dt.date(d.year, 1, 1)).days
            total += (nxt - d).days / year_days
            d = nxt
        return total
    return NUM


def _coupon_period(settle, maturity, freq):
    """(prev_coupon, next_coupon, count) for COUP* functions.
    Coupon dates step back from maturity by 12/freq months. prev is
    the latest coupon date <= settlement; next is the first after it;
    count is the number of coupons in (settlement, maturity]."""
    step = 12 // freq
    nxt = maturity
    count = 0
    while nxt > settle:
        count += 1
        prev = _shift_months(maturity, -step * count)
        if prev <= settle:
            return prev, nxt, count
        nxt = prev
    return maturity, maturity, 0


def _coup(settle, maturity, freq, basis, kind):
    """COUP* family (Excel semantics). Basis 1 counts actual days;
    bases 0/2/3 use the 30/360 US day count and basis 4 the European
    one for the within-period counts; COUPDAYS is 360/freq except
    under basis 1, where it is the period's actual length."""
    if maturity <= settle or freq not in (1, 2, 4) or basis < 0 or basis > 4:
        return NUM
    prev, nxt, count = _coupon_period(settle, maturity, freq)
    if kind == "COUPNUM":
        return float(count)
    if kind == "COUPPCD":
        return _date_to_serial(prev)
    if kind == "COUPNCD":
        return _date_to_serial(nxt)
    if basis == 1:
        period = float((nxt - prev).days)
        bs = float((settle - prev).days)
        nc = float((nxt - settle).days)
    else:
        euro = basis == 4
        period = 360.0 / freq
        bs = _days360(prev, settle, euro)
        nc = _days360(settle, nxt, euro)
    if kind == "COUPDAYS":
        return period
    if kind == "COUPDAYBS":
        return bs
    if kind == "COUPDAYSNC":
        return nc
    return VALUE


def _time_seconds(v: object) -> object:
    """Serial -> seconds since midnight (0..86399), or an ExcelError.
    The date part is discarded, as in Excel's HOUR/MINUTE/SECOND; a
    negative serial is #NUM!. Rounding to the nearest second absorbs
    the binary-float residue of TIME() fractions."""
    if not _is_num(v):
        return VALUE
    x = float(v)  # type: ignore[arg-type]
    if x < 0:
        return NUM
    return int(round((x - math.floor(x)) * 86400.0)) % 86400


_MONTH_LOOKUP: dict[str, int] = {}
for _i, _n in enumerate(_MONTHS_FULL):
    _MONTH_LOOKUP[_n.lower()] = _i + 1
    _MONTH_LOOKUP[_n[:3].lower()] = _i + 1

_DATE_ISO_RE = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})$")
_DATE_MDY_RE = re.compile(r"^(\d{1,2})([/-])(\d{1,2})\2(\d{2,4})$")
_DATE_DMONY_RE = re.compile(r"^(\d{1,2})[-\s]([A-Za-z]+)[-\s](\d{2,4})$")
_DATE_MONDY_RE = re.compile(r"^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{2,4})$")
_TIME_TAIL_RE = re.compile(
    r"\s+(\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:[AaPp][Mm])?)$")
_TIME_RE = re.compile(
    r"^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?\s*([AaPp][Mm])?$")


def _make_date(y: int, m: int, d: int) -> "_date_dt.date | None":
    """Build a date with Excel's two-digit-year rule (00-29 -> 2000s,
    30-99 -> 1900s); None for an invalid or pre-1900 date."""
    if y < 100:
        y += 2000 if y <= 29 else 1900
    try:
        out = _date_dt.date(y, m, d)
    except ValueError:
        return None
    return out if out >= _date_dt.date(1900, 1, 1) else None


def _parse_date_text(s: str) -> "_date_dt.date | None":
    """Parse the deterministic DATEVALUE date shapes: ISO yyyy-m-d,
    US m/d/y or m-d-y, d-Mon-y, and Month d, y (full or 3-letter month
    names). A year is always required — Excel's current-year default
    for a missing year is non-deterministic and stays out of scope."""
    m = _DATE_ISO_RE.match(s)
    if m:
        return _make_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = _DATE_MDY_RE.match(s)
    if m:
        return _make_date(int(m.group(4)), int(m.group(1)), int(m.group(3)))
    m = _DATE_DMONY_RE.match(s)
    if m:
        mon = _MONTH_LOOKUP.get(m.group(2).lower())
        return None if mon is None else _make_date(
            int(m.group(3)), mon, int(m.group(1)))
    m = _DATE_MONDY_RE.match(s)
    if m:
        mon = _MONTH_LOOKUP.get(m.group(1).lower())
        return None if mon is None else _make_date(
            int(m.group(3)), mon, int(m.group(2)))
    return None


def _parse_time_text(s: str) -> "float | None":
    """Parse a TIMEVALUE time shape (h:mm, h:mm:ss, optional fractional
    seconds, optional AM/PM) into seconds since midnight; None when
    the shape or a field range is invalid (#VALUE! in Excel)."""
    m = _TIME_RE.match(s)
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    sec = int(m.group(3)) if m.group(3) else 0
    frac = float("0." + m.group(4)) if m.group(4) else 0.0
    if mi > 59 or sec > 59:
        return None
    ampm = m.group(5)
    if ampm:
        if not 1 <= h <= 12:
            return None
        if ampm.lower() == "pm":
            h = h % 12 + 12
        else:
            h = h % 12
    elif h > 23:
        return None
    return h * 3600 + mi * 60 + sec + frac


def _split_datetime(s: str) -> "tuple[str, str] | None":
    """Split a combined 'date time' string into its two parts."""
    m = _TIME_TAIL_RE.search(s)
    if not m:
        return None
    return s[:m.start()].strip(), m.group(1).strip()


def _datevalue_from_text(v: object) -> object:
    """DATEVALUE(text): the serial for a date written as text, in the
    shapes _parse_date_text accepts. A combined date+time string keeps
    only its date part, as in Excel. Anything else — a number, an
    unrecognised shape, an invalid date — is #VALUE!."""
    if not isinstance(v, str):
        return VALUE
    s = v.strip()
    if not s:
        return VALUE
    d = _parse_date_text(s)
    if d is None:
        split = _split_datetime(s)
        if split is not None and _parse_time_text(split[1]) is not None:
            d = _parse_date_text(split[0])
    return VALUE if d is None else _date_to_serial(d)


def _timevalue_from_text(v: object) -> object:
    """TIMEVALUE(text): the fraction of the day for a time written as
    text. A combined date+time string keeps only its time part, as in
    Excel. Anything else is #VALUE!."""
    if not isinstance(v, str):
        return VALUE
    s = v.strip()
    if not s:
        return VALUE
    t = _parse_time_text(s)
    if t is None:
        split = _split_datetime(s)
        if split is not None and _parse_date_text(split[0]) is not None:
            t = _parse_time_text(split[1])
    return VALUE if t is None else t / 86400.0


def _holiday_serials(values: list) -> set[int] | None:
    """Holiday list -> set of serial ints; None if any entry is not a
    date-like number (Excel treats a bad holiday entry as #VALUE!)."""
    out: set[int] = set()
    for v in values:
        if v is None:
            continue
        if not _is_num(v):
            return None
        out.add(int(float(v)))  # type: ignore[arg-type]
    return out


_DEFAULT_WEEKEND = frozenset({5, 6})  # Sat/Sun, Mon=0 numbering

# Excel weekend codes for the .INTL functions: code -> Mon=0 weekday set.
_WEEKEND_CODES: dict[int, frozenset[int]] = {
    1: frozenset({5, 6}), 2: frozenset({6, 0}), 3: frozenset({0, 1}),
    4: frozenset({1, 2}), 5: frozenset({2, 3}), 6: frozenset({3, 4}),
    7: frozenset({4, 5}), 11: frozenset({6}), 12: frozenset({0}),
    13: frozenset({1}), 14: frozenset({2}), 15: frozenset({3}),
    16: frozenset({4}), 17: frozenset({5}),
}


def _weekend_set(spec: object) -> frozenset[int] | None:
    """Weekend argument of NETWORKDAYS.INTL / WORKDAY.INTL -> Mon=0
    weekday set, or None for an invalid spec (#VALUE! in Excel).
    Accepts a code number (1-7, 11-17) or a 7-character string of
    0/1 for Mon..Sun; an all-weekend string is invalid, as in Excel."""
    if _is_num(spec):
        return _WEEKEND_CODES.get(int(float(spec)))  # type: ignore[arg-type]
    if isinstance(spec, str):
        if len(spec) != 7 or any(c not in "01" for c in spec):
            return None
        out = frozenset(i for i, c in enumerate(spec) if c == "1")
        return out if len(out) < 7 else None
    return None


def _is_workday(d: "_date_dt.date", holidays: set[int],
                weekend: frozenset[int] = _DEFAULT_WEEKEND) -> bool:
    return d.weekday() not in weekend and int(_date_to_serial(d)) not in holidays


def _networkdays(a: "_date_dt.date", b: "_date_dt.date",
                 holidays: set[int],
                 weekend: frozenset[int] = _DEFAULT_WEEKEND) -> float:
    """NETWORKDAYS: working days in [a, b] inclusive, minus holidays
    that fall on working days; reversed ranges count negative (Excel)."""
    if b < a:
        return -_networkdays(b, a, holidays, weekend)
    count = 0
    d = a
    while d <= b:
        if _is_workday(d, holidays, weekend):
            count += 1
        d += _date_dt.timedelta(days=1)
    return float(count)


def _workday(start: "_date_dt.date", days: int,
             holidays: set[int],
             weekend: frozenset[int] = _DEFAULT_WEEKEND) -> "_date_dt.date":
    """WORKDAY: move `days` working days from start, skipping weekend
    days and holidays; the start day itself is never counted."""
    step = 1 if days >= 0 else -1
    remaining = abs(days)
    d = start
    while remaining:
        d += _date_dt.timedelta(days=step)
        if _is_workday(d, holidays, weekend):
            remaining -= 1
    return d


def _text_format(value: object, fmt: object) -> object:
    """TEXT(value, format): the common generated-workbook formats —
    fixed decimals (0.00), thousands grouping (#,##0.00), percent
    (0%), a $ prefix ($#,##0.00), and date formats built from
    yyyy/yy/mmmm/mmm/mm/m/dd/d over the Excel serial (day 0 =
    1899-12-30). A non-numeric value is returned as its text, as
    Excel does. Anything else is #VALUE!."""
    if not isinstance(fmt, str) or not fmt:
        return VALUE
    if not _is_num(value):
        t = _to_text(value)
        return t if not isinstance(t, ExcelError) else t
    v = float(value)  # type: ignore[arg-type]
    low = fmt.lower()
    if "y" in low or ("d" in low and "m" in low):
        import datetime as _dt
        try:
            day = _dt.datetime(1899, 12, 30) + _dt.timedelta(days=v)
        except OverflowError:
            return VALUE
        out: list[str] = []
        i = 0
        while i < len(fmt):
            rest = low[i:]
            if rest.startswith("yyyy"):
                out.append(f"{day.year:04d}"); i += 4
            elif rest.startswith("yy"):
                out.append(f"{day.year % 100:02d}"); i += 2
            elif rest.startswith("mmmm"):
                out.append(_MONTHS_FULL[day.month - 1]); i += 4
            elif rest.startswith("mmm"):
                out.append(_MONTHS_ABBR[day.month - 1]); i += 3
            elif rest.startswith("mm"):
                out.append(f"{day.month:02d}"); i += 2
            elif rest.startswith("dd"):
                out.append(f"{day.day:02d}"); i += 2
            elif rest.startswith("m"):
                out.append(str(day.month)); i += 1
            elif rest.startswith("d"):
                out.append(str(day.day)); i += 1
            else:
                out.append(fmt[i]); i += 1
        return "".join(out)
    prefix = ""
    body = fmt
    if body.startswith("$"):
        prefix, body = "$", body[1:]
    pct = body.endswith("%")
    if pct:
        body = body[:-1]
    if not re.fullmatch(r"[#0,]+(?:\.[#0]+)?", body):
        return VALUE
    grouping = "," in body
    intpat, _, decpat = body.partition(".")
    if "0" not in intpat:
        return VALUE
    decimals = len(decpat)
    min_dec = decpat.count("0")
    scaled = _round_half_away(v * (100.0 if pct else 1.0), decimals)
    neg = scaled < 0
    scaled = abs(scaled)
    int_part = int(scaled)
    frac = scaled - int_part
    int_str = f"{int_part:,}" if grouping else str(int_part)
    out = ("-" if neg else "") + prefix + int_str
    if decimals:
        # Build the fractional digits from the rounded value to avoid
        # a second, banker's rounding inside float formatting.
        frac_digits = int(round(frac * (10 ** decimals)))
        if frac_digits >= 10 ** decimals:  # carried into the integer
            int_str = f"{int_part + 1:,}" if grouping else str(int_part + 1)
            out = ("-" if neg else "") + prefix + int_str
            frac_digits = 0
        dstr = str(frac_digits).rjust(decimals, "0")
        while len(dstr) > min_dec and dstr.endswith("0"):
            dstr = dstr[:-1]
        if dstr:
            out += "." + dstr
    return out + ("%" if pct else "")


class Evaluator:
    def __init__(self, resolve: Resolver, resolve_range: RangeResolver,
                 current_sheet: str) -> None:
        self.resolve = resolve
        self.resolve_range = resolve_range
        self.current_sheet = current_sheet

    def eval(self, node) -> object:
        kind = node[0]
        if kind in ("num", "str", "bool"):
            return node[1]
        if kind == "name":
            return NAME
        if kind == "ref":
            sheet = node[1] or self.current_sheet
            return self.resolve(sheet, node[2])
        if kind == "range":
            sheet = node[1] or self.current_sheet
            return self.resolve_range(sheet, node[2], node[3])
        if kind == "percent":
            v = _to_num(self.eval(node[1]))
            return v if isinstance(v, ExcelError) else v / 100.0
        if kind == "unary":
            v = _to_num(self.eval(node[2]))
            if isinstance(v, ExcelError):
                return v
            return -v if node[1] == "-" else v
        if kind == "binop":
            return self._binop(node[1], node[2], node[3])
        if kind == "call":
            return self._call(node[1], node[2])
        raise ValueError(f"unknown AST node {kind!r}")  # pragma: no cover

    def _binop(self, op: str, lnode, rnode) -> object:
        if op == "&":
            lt, rt = _to_text(self.eval(lnode)), _to_text(self.eval(rnode))
            if isinstance(lt, ExcelError):
                return lt
            if isinstance(rt, ExcelError):
                return rt
            return str(lt) + str(rt)
        left, right = self.eval(lnode), self.eval(rnode)
        if isinstance(left, list) or isinstance(right, list):
            return VALUE
        if op in ("=", "<>", "<", "<=", ">", ">="):
            return self._compare(op, left, right)
        ln, rn = _to_num(left), _to_num(right)
        if isinstance(ln, ExcelError):
            return ln
        if isinstance(rn, ExcelError):
            return rn
        if op == "+":
            return ln + rn  # type: ignore[operator]
        if op == "-":
            return ln - rn  # type: ignore[operator]
        if op == "*":
            return ln * rn  # type: ignore[operator]
        if op == "/":
            return DIV0 if rn == 0 else ln / rn  # type: ignore[operator]
        if op == "^":
            try:
                return math.pow(ln, rn)  # type: ignore[arg-type]
            except (OverflowError, ValueError):
                return VALUE
        return NAME  # pragma: no cover

    @staticmethod
    def _compare(op: str, left: object, right: object) -> object:
        if isinstance(left, ExcelError):
            return left
        if isinstance(right, ExcelError):
            return right
        if _is_num(left) and _is_num(right):
            a, b = float(left), float(right)  # type: ignore[arg-type]
        elif isinstance(left, str) and isinstance(right, str):
            a, b = left.casefold(), right.casefold()
        elif isinstance(left, bool) and isinstance(right, bool):
            a, b = left, right
        elif left is None and _is_num(right):
            a, b = 0.0, float(right)  # type: ignore[arg-type]
        elif right is None and _is_num(left):
            a, b = float(left), 0.0  # type: ignore[arg-type]
        else:
            return VALUE
        return {"=": a == b, "<>": a != b, "<": a < b,
                "<=": a <= b, ">": a > b, ">=": a >= b}[op]

    # functions ---------------------------------------------------------
    def _call(self, name: str, arg_nodes: list) -> object:
        if name == "IF":
            if len(arg_nodes) not in (2, 3):
                return VALUE
            cond = self.eval(arg_nodes[0])
            if isinstance(cond, ExcelError):
                return cond
            truthy = cond if isinstance(cond, bool) else (_to_num(cond) not in (0.0,) if _is_num(_to_num(cond)) else False)
            if truthy:
                return self.eval(arg_nodes[1])
            return self.eval(arg_nodes[2]) if len(arg_nodes) == 3 else False
        if name == "IFERROR":
            if len(arg_nodes) != 2:
                return VALUE
            v = self.eval(arg_nodes[0])
            return self.eval(arg_nodes[1]) if isinstance(v, ExcelError) else v
        if name == "IFNA":
            if len(arg_nodes) != 2:
                return VALUE
            v = self.eval(arg_nodes[0])
            return self.eval(arg_nodes[1]) if v == NA else v
        if name == "IFS":
            # IFS(cond1, value1, [cond2, value2, ...]) — first true
            # condition wins; no true condition is #N/A, never a
            # silent FALSE. Lazy: later branches are not evaluated
            # once a condition matches.
            if len(arg_nodes) < 2 or len(arg_nodes) % 2:
                return VALUE
            for i in range(0, len(arg_nodes), 2):
                cond = self.eval(arg_nodes[i])
                if isinstance(cond, ExcelError):
                    return cond
                truthy = cond if isinstance(cond, bool) else (
                    _to_num(cond) not in (0.0,) if _is_num(_to_num(cond)) else False)
                if truthy:
                    return self.eval(arg_nodes[i + 1])
            return NA
        if name == "SWITCH":
            # SWITCH(expr, match1, result1, ..., [default]) — exact
            # match (text case-insensitive, like Excel); an unmatched
            # expression with no default is #N/A. Lazy like IFS.
            if len(arg_nodes) < 3:
                return VALUE
            expr = self.eval(arg_nodes[0])
            if isinstance(expr, ExcelError):
                return expr
            pairs = len(arg_nodes) - 1
            has_default = pairs % 2 == 1
            pair_count = pairs - 1 if has_default else pairs
            for i in range(1, 1 + pair_count, 2):
                mv = self.eval(arg_nodes[i])
                if isinstance(mv, ExcelError):
                    return mv
                if _criteria_match(mv, expr):
                    return self.eval(arg_nodes[i + 1])
            if has_default:
                return self.eval(arg_nodes[-1])
            return NA
        if name in ("SUMIFS", "COUNTIFS", "AVERAGEIFS", "MAXIFS", "MINIFS"):
            # Multi-criteria aggregation. SUMIFS/AVERAGEIFS take the
            # value range FIRST, then (criteria_range, criteria) pairs;
            # COUNTIFS is pairs only. Ranges stay separate, as in SUMIF.
            lead = 0 if name == "COUNTIFS" else 1
            if len(arg_nodes) < lead + 2 or (len(arg_nodes) - lead) % 2:
                return VALUE
            ranges: list[list] = []
            criteria: list[object] = []
            for i in range(lead, len(arg_nodes), 2):
                rv = self.eval(arg_nodes[i])
                if isinstance(rv, ExcelError):
                    return rv
                ranges.append(rv if isinstance(rv, list) else [rv])
                cv = self.eval(arg_nodes[i + 1])
                if isinstance(cv, ExcelError):
                    return cv
                criteria.append(cv)
            if len({len(r) for r in ranges}) != 1:
                return VALUE
            for r in ranges:
                for v in r:
                    if isinstance(v, ExcelError):
                        return v
            keep = [i for i in range(len(ranges[0]))
                    if all(_criteria_match(r[i], c)
                           for r, c in zip(ranges, criteria))]
            if name == "COUNTIFS":
                return float(len(keep))
            vals = self.eval(arg_nodes[0])
            if isinstance(vals, ExcelError):
                return vals
            sum_vals = vals if isinstance(vals, list) else [vals]
            if len(sum_vals) != len(ranges[0]):
                return VALUE
            matched = [float(sum_vals[i]) for i in keep
                       if _is_num(sum_vals[i])]
            if name == "SUMIFS":
                return sum(matched)
            if name == "MAXIFS":
                return max(matched) if matched else 0.0
            if name == "MINIFS":
                return min(matched) if matched else 0.0
            return sum(matched) / len(matched) if matched else DIV0
        if name == "XLOOKUP":
            # XLOOKUP(lookup, lookup_array, return_array,
            #          [if_not_found], [match_mode], [search_mode])
            # match_mode: 0 exact (default), -1 exact-or-next-smaller,
            # 1 exact-or-next-larger. search_mode: 1 first-to-last
            # (default), -1 last-to-first; binary modes (2/-2) fall back
            # to a linear scan, which returns the same value on the
            # sorted arrays binary search requires.
            if len(arg_nodes) not in (3, 4, 5, 6):
                return VALUE
            lookup = self.eval(arg_nodes[0])
            if isinstance(lookup, ExcelError):
                return lookup
            la = self.eval(arg_nodes[1])
            if isinstance(la, ExcelError):
                return la
            ra = self.eval(arg_nodes[2])
            if isinstance(ra, ExcelError):
                return ra
            keys = la if isinstance(la, list) else [la]
            rets = ra if isinstance(ra, list) else [ra]
            if not keys or len(rets) % len(keys):
                return VALUE
            per = len(rets) // len(keys)  # return columns per key
            match_mode = 0.0
            if len(arg_nodes) >= 5:
                mm = self.eval(arg_nodes[4])
                if isinstance(mm, ExcelError):
                    return mm
                if not _is_num(mm):
                    return VALUE
                match_mode = float(mm)  # type: ignore[arg-type]
            search_mode = 1.0
            if len(arg_nodes) >= 6:
                sm = self.eval(arg_nodes[5])
                if isinstance(sm, ExcelError):
                    return sm
                if not _is_num(sm):
                    return VALUE
                search_mode = float(sm)  # type: ignore[arg-type]
            order = range(len(keys) - 1, -1, -1) if search_mode < 0 else range(len(keys))
            found: int | None = None
            for i in order:
                if _criteria_match(keys[i], lookup):
                    found = i
                    break
            if found is None and match_mode in (-1.0, 1.0):
                for i in order:
                    cmp = _lookup_cmp(keys[i], lookup)
                    if cmp is None or cmp == 0:
                        continue
                    if match_mode == -1.0 and cmp < 0:
                        if found is None or _lookup_cmp(keys[i], keys[found]) == 1:  # type: ignore[arg-type]
                            found = i
                    if match_mode == 1.0 and cmp > 0:
                        if found is None or _lookup_cmp(keys[i], keys[found]) == -1:  # type: ignore[arg-type]
                            found = i
            if found is None:
                if len(arg_nodes) >= 4:
                    return self.eval(arg_nodes[3])
                return NA
            row = rets[found * per:(found + 1) * per]
            return row[0] if per == 1 else row
        if name == "VLOOKUP":
            if len(arg_nodes) not in (3, 4):
                return VALUE
            lookup = self.eval(arg_nodes[0])
            if isinstance(lookup, ExcelError):
                return lookup
            table = self.eval(arg_nodes[1])
            if isinstance(table, ExcelError):
                return table
            width = _range_width(arg_nodes[1])
            if width is None:
                return VALUE
            cells = table if isinstance(table, list) else [table]
            rows = [cells[i:i + width] for i in range(0, len(cells), width)]
            col = self.eval(arg_nodes[2])
            if not _is_num(col):
                return VALUE
            idx = int(col)  # type: ignore[arg-type]
            if idx < 1 or idx > width:
                return REF
            exact = False
            if len(arg_nodes) == 4:
                flag = self.eval(arg_nodes[3])
                if isinstance(flag, ExcelError):
                    return flag
                exact = flag is False or (_is_num(flag) and float(flag) == 0.0)  # type: ignore[arg-type]
            if exact:
                for row in rows:
                    if _criteria_match(row[0], lookup):
                        return row[idx - 1]
                return NA
            found = None
            for row in rows:
                cmp = _lookup_cmp(row[0], lookup)
                if cmp is not None and cmp <= 0:
                    found = row
            return found[idx - 1] if found is not None else NA
        if name == "CHOOSE":
            # Only the chosen argument is evaluated — an error in an
            # unchosen branch never surfaces (Excel semantics).
            if len(arg_nodes) < 2:
                return VALUE
            idx_v = self.eval(arg_nodes[0])
            if isinstance(idx_v, ExcelError):
                return idx_v
            if not _is_num(idx_v):
                return VALUE
            idx = int(idx_v)  # type: ignore[arg-type]
            if idx < 1 or idx > len(arg_nodes) - 1:
                return VALUE
            return self.eval(arg_nodes[idx])
        if name == "OFFSET":
            # Returns a shifted reference: a single value, or the flat
            # row-major list a range resolves to everywhere else here.
            if len(arg_nodes) not in (3, 4, 5):
                return VALUE
            base = arg_nodes[0]
            if base[0] == "ref":
                c1, r1 = split_ref(base[2])
                base_w, base_h = 1, 1
            elif base[0] == "range":
                c1, r1 = split_ref(base[2])
                c2, r2 = split_ref(base[3])
                base_w, base_h = abs(c2 - c1) + 1, abs(r2 - r1) + 1
            else:
                return VALUE
            sheet = base[1] or self.current_sheet
            nums: list[float] = []
            for node in arg_nodes[1:]:
                v = self.eval(node)
                if isinstance(v, ExcelError):
                    return v
                if not _is_num(v):
                    return VALUE
                nums.append(float(v))  # type: ignore[arg-type]
            new_c, new_r = c1 + int(nums[1]), r1 + int(nums[0])
            if new_c < 1 or new_r < 1:
                return REF
            height = int(nums[2]) if len(nums) >= 3 else base_h
            width = int(nums[3]) if len(nums) >= 4 else base_w
            if height < 1 or width < 1:
                return REF
            start = f"{num_to_col(new_c)}{new_r}"
            if height == 1 and width == 1:
                return self.resolve(sheet, start)
            end = f"{num_to_col(new_c + width - 1)}{new_r + height - 1}"
            return self.resolve_range(sheet, start, end)
        if name in ("ROW", "COLUMN", "ROWS", "COLUMNS"):
            # Reference-shape functions read the AST node, not the
            # value: ROW(ref) is the ref's row even when the cell is
            # empty. ROW over a range returns one row number per row
            # (COLUMN likewise per column), so SUM(ROW(A1:A3)) works.
            # No argument is #VALUE!: pyrecalc has no containing-cell
            # context to answer ROW() with, stated rather than faked.
            if len(arg_nodes) != 1:
                return VALUE
            node = arg_nodes[0]
            if node[0] == "ref":
                c, r = split_ref(node[2])
                if name == "ROW":
                    return float(r)
                if name == "COLUMN":
                    return float(c)
                return 1.0
            if node[0] == "range":
                c1, r1 = split_ref(node[2])
                c2, r2 = split_ref(node[3])
                rows, cols = abs(r2 - r1) + 1, abs(c2 - c1) + 1
                if name == "ROWS":
                    return float(rows)
                if name == "COLUMNS":
                    return float(cols)
                if name == "ROW":
                    lo = min(r1, r2)
                    return [float(lo + i) for i in range(rows)]
                lo = min(c1, c2)
                return [float(lo + i) for i in range(cols)]
            return VALUE
        if name == "INDEX":
            if len(arg_nodes) not in (2, 3):
                return VALUE
            width = _range_width(arg_nodes[0])
            if width is None:
                return VALUE
            arr = self.eval(arg_nodes[0])
            if isinstance(arr, ExcelError):
                return arr
            cells = arr if isinstance(arr, list) else [arr]
            rows = [cells[i:i + width] for i in range(0, len(cells), width)]
            rn = self.eval(arg_nodes[1])
            if not _is_num(rn):
                return VALUE
            r = int(rn)  # type: ignore[arg-type]
            if len(arg_nodes) == 2 and (width == 1 or len(rows) == 1):
                flat = cells
                return flat[r - 1] if 1 <= r <= len(flat) else REF
            if r < 1 or r > len(rows):
                return REF
            if len(arg_nodes) == 2:
                return rows[r - 1]
            cn = self.eval(arg_nodes[2])
            if not _is_num(cn):
                return VALUE
            c = int(cn)  # type: ignore[arg-type]
            return rows[r - 1][c - 1] if 1 <= c <= width else REF
        if name == "MATCH":
            if len(arg_nodes) not in (2, 3):
                return VALUE
            lookup = self.eval(arg_nodes[0])
            if isinstance(lookup, ExcelError):
                return lookup
            arr = self.eval(arg_nodes[1])
            if isinstance(arr, ExcelError):
                return arr
            vals = arr if isinstance(arr, list) else [arr]
            mtype = 1.0
            if len(arg_nodes) == 3:
                t = self.eval(arg_nodes[2])
                if isinstance(t, ExcelError):
                    return t
                if not _is_num(t):
                    return VALUE
                mtype = float(t)  # type: ignore[arg-type]
            if mtype == 0:
                for i, v in enumerate(vals):
                    if _criteria_match(v, lookup):
                        return float(i + 1)
                return NA
            best: int | None = None
            for i, v in enumerate(vals):
                cmp = _lookup_cmp(v, lookup)
                if cmp is None:
                    continue
                if mtype > 0 and cmp <= 0:
                    best = i
                if mtype < 0 and cmp >= 0:
                    best = i
            return float(best + 1) if best is not None else NA
        if name in ("SUMIF", "COUNTIF", "AVERAGEIF"):
            # Criteria functions keep their ranges separate — the generic
            # path below flattens every argument together and would lose
            # which values the criteria applies to.
            if len(arg_nodes) not in (2, 3):
                return VALUE
            crit_range = self.eval(arg_nodes[0])
            criteria = self.eval(arg_nodes[1])
            if isinstance(criteria, ExcelError):
                return criteria
            crit_vals = crit_range if isinstance(crit_range, list) else [crit_range]
            for v in crit_vals:
                if isinstance(v, ExcelError):
                    return v
            if name == "COUNTIF":
                if len(arg_nodes) != 2:
                    return VALUE
                return float(sum(1 for v in crit_vals
                                 if _criteria_match(v, criteria)))
            sum_range = self.eval(arg_nodes[2]) if len(arg_nodes) == 3 else crit_range
            if isinstance(sum_range, ExcelError):
                return sum_range
            sum_vals = sum_range if isinstance(sum_range, list) else [sum_range]
            for v in sum_vals:
                if isinstance(v, ExcelError):
                    return v
            matched = [float(sv) for cv, sv in zip(crit_vals, sum_vals)
                       if _criteria_match(cv, criteria) and _is_num(sv)]
            if name == "SUMIF":
                return sum(matched)
            return sum(matched) / len(matched) if matched else DIV0
        if name == "SUMPRODUCT":
            arrays = []
            for a in arg_nodes:
                v = self.eval(a)
                vals = v if isinstance(v, list) else [v]
                for item in vals:
                    if isinstance(item, ExcelError):
                        return item
                arrays.append([float(x) if _is_num(x) else 0.0 for x in vals])
            if not arrays or len({len(a) for a in arrays}) != 1:
                return VALUE
            return sum(math.prod(col) for col in zip(*arrays))
        if name in ("AND", "OR", "NOT"):
            vals = [self.eval(a) for a in arg_nodes]
            for v in _flatten(vals):
                if isinstance(v, ExcelError):
                    return v
            flat = [v for v in _flatten(vals) if v is not None]
            bools = [v if isinstance(v, bool) else (float(v) != 0.0 if _is_num(v) else None) for v in flat]
            if any(b is None for b in bools):
                return VALUE
            if name == "AND":
                return all(bools)
            if name == "OR":
                return any(bools)
            return not bools[0] if len(bools) == 1 else VALUE

        args = [self.eval(a) for a in arg_nodes]
        flat = _flatten(args)
        for v in flat:
            if isinstance(v, ExcelError):
                return v
        nums = [float(v) for v in flat if _is_num(v)]

        if name == "SUM":
            return sum(nums)
        if name == "AVERAGE":
            return sum(nums) / len(nums) if nums else DIV0
        if name == "MIN":
            return min(nums) if nums else 0.0
        if name == "MAX":
            return max(nums) if nums else 0.0
        if name == "COUNT":
            return float(len(nums))
        if name == "COUNTA":
            return float(len([v for v in flat if v is not None and v != ""]))
        if name == "COUNTBLANK":
            return float(len([v for v in flat if v is None or v == ""]))
        if name in ("LARGE", "SMALL"):
            # LARGE/SMALL(array, k) — the k-th largest/smallest number
            # in the array; text and blanks in the range are ignored,
            # as in Excel. k out of range is #NUM!.
            if len(args) != 2 or not _is_num(args[1]):
                return VALUE
            vals = [float(v) for v in _flatten([args[0]]) if _is_num(v)]
            k = int(args[1])  # type: ignore[arg-type]
            if k < 1 or k > len(vals):
                return NUM
            vals.sort(reverse=name == "LARGE")
            return vals[k - 1]
        if name == "MEDIAN":
            # MEDIAN — the middle number (mean of the two middle
            # numbers for an even count); text/blanks ignored. No
            # numbers is #NUM!, as in Excel.
            if not nums:
                return NUM
            s = sorted(nums)
            n = len(s)
            return s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2
        if name in ("PERCENTILE.INC", "PERCENTILE", "PERCENTILE.EXC",
                    "QUARTILE.INC", "QUARTILE", "QUARTILE.EXC"):
            # Percentile/quartile over the numbers in the first
            # argument only (text/blanks ignored). INC interpolates on
            # rank k*(n-1); EXC on rank k*(n+1) and is #NUM! when that
            # rank falls outside 1..n. QUARTILE maps quart 0..4 (INC)
            # or 1..3 (EXC) to k = quart/4; a bad quart or k is #NUM!.
            if len(args) != 2 or not _is_num(args[1]):
                return VALUE
            vals = sorted(float(v) for v in _flatten([args[0]]) if _is_num(v))
            if not vals:
                return NUM
            exc = name.endswith(".EXC")
            if name.startswith("QUARTILE"):
                quart = int(args[1])  # type: ignore[arg-type]
                if quart < (1 if exc else 0) or quart > (3 if exc else 4):
                    return NUM
                k = quart / 4
            else:
                k = float(args[1])  # type: ignore[arg-type]
            n = len(vals)
            if exc:
                if k <= 0 or k >= 1:
                    return NUM
                rank = k * (n + 1)
                if rank < 1 or rank > n:
                    return NUM
            else:
                if k < 0 or k > 1:
                    return NUM
                rank = k * (n - 1) + 1
            lo = int(math.floor(rank))
            hi = int(math.ceil(rank))
            if lo == hi:
                return vals[lo - 1]
            return vals[lo - 1] + (rank - lo) * (vals[hi - 1] - vals[lo - 1])
        if name in ("RANK.EQ", "RANK", "RANK.AVG"):
            # RANK(number, ref, [order]) — order 0/omitted ranks
            # largest-first, any nonzero order smallest-first. The
            # number must occur in ref (else #N/A). EQ gives ties the
            # top rank; AVG gives ties the mean of the tied ranks.
            if len(args) not in (2, 3) or not _is_num(args[0]):
                return VALUE
            if len(args) == 3 and not _is_num(args[2]):
                return VALUE
            target = float(args[0])  # type: ignore[arg-type]
            vals = [float(v) for v in _flatten([args[1]]) if _is_num(v)]
            if target not in vals:
                return NA
            ascending = len(args) == 3 and float(args[2]) != 0.0  # type: ignore[arg-type]
            if ascending:
                better = sum(1 for v in vals if v < target)
            else:
                better = sum(1 for v in vals if v > target)
            ties = sum(1 for v in vals if v == target)
            if name == "RANK.AVG":
                return float(better + (ties + 1) / 2)
            return float(better + 1)
        if name == "DATE":
            # DATE(year, month, day) — Excel rolls overflow months and
            # days forward (DATE(2023,13,32) = 2024-02-01); years
            # 0..1899 mean 1900+year. A result before 1900-01-01 is
            # #NUM!.
            if len(args) != 3 or not all(_is_num(a) for a in args):
                return VALUE
            y, m, d = (int(a) for a in args)  # type: ignore[arg-type]
            if 0 <= y < 1900:
                y += 1900
            if y < 0:
                return NUM
            total = y * 12 + (m - 1)
            yy, mm = divmod(total, 12)
            try:
                base = _date_dt.date(yy, mm + 1, 1) + _date_dt.timedelta(days=d - 1)
            except (ValueError, OverflowError):
                return NUM
            serial = _date_to_serial(base)
            return serial if serial >= 0 else NUM
        if name in ("YEAR", "MONTH", "DAY"):
            if len(args) != 1:
                return VALUE
            dt = _serial_to_date(args[0])
            if isinstance(dt, ExcelError):
                return dt
            return float(dt.year if name == "YEAR" else  # type: ignore[attr-defined]
                         dt.month if name == "MONTH" else dt.day)  # type: ignore[attr-defined]
        if name in ("EDATE", "EOMONTH"):
            if len(args) != 2 or not _is_num(args[1]):
                return VALUE
            dt = _serial_to_date(args[0])
            if isinstance(dt, ExcelError):
                return dt
            months = int(args[1])  # type: ignore[arg-type]
            if name == "EDATE":
                out = _shift_months(dt, months)  # type: ignore[arg-type]
            else:
                shifted = _shift_months(dt.replace(day=1), months)  # type: ignore[attr-defined]
                out = _shift_months(shifted, 1) - _date_dt.timedelta(days=1)
            serial = _date_to_serial(out)
            return serial if serial >= 0 else NUM
        if name == "WEEKDAY":
            # WEEKDAY(serial, [return_type]): 1 = Sun 1..Sat 7 (default),
            # 2 = Mon 1..Sun 7, 3 = Mon 0..Sun 6.
            if len(args) not in (1, 2):
                return VALUE
            dt = _serial_to_date(args[0])
            if isinstance(dt, ExcelError):
                return dt
            rtype = 1
            if len(args) == 2:
                if not _is_num(args[1]):
                    return VALUE
                rtype = int(args[1])  # type: ignore[arg-type]
            mon0 = dt.weekday()  # type: ignore[attr-defined]
            if rtype == 1:
                return float((mon0 + 1) % 7 + 1)
            if rtype == 2:
                return float(mon0 + 1)
            if rtype == 3:
                return float(mon0)
            return VALUE
        if name in ("WEEKNUM", "ISOWEEKNUM"):
            if name == "WEEKNUM" and len(args) not in (1, 2):
                return VALUE
            if name == "ISOWEEKNUM" and len(args) != 1:
                return VALUE
            dt = _serial_to_date(args[0])
            if isinstance(dt, ExcelError):
                return dt
            if name == "ISOWEEKNUM":
                return float(dt.isocalendar()[1])  # type: ignore[attr-defined]
            rtype = 1
            if len(args) == 2:
                if not _is_num(args[1]):
                    return VALUE
                rtype = int(args[1])  # type: ignore[arg-type]
            return _weeknum(dt, rtype)  # type: ignore[arg-type]
        if name == "DAYS":
            if len(args) != 2:
                return VALUE
            a, b = _serial_to_date(args[0]), _serial_to_date(args[1])
            if isinstance(a, ExcelError):
                return a
            if isinstance(b, ExcelError):
                return b
            return float((a - b).days)  # type: ignore[operator]
        if name == "DATEDIF":
            if len(args) != 3 or not isinstance(args[2], str):
                return VALUE
            a, b = _serial_to_date(args[0]), _serial_to_date(args[1])
            if isinstance(a, ExcelError):
                return a
            if isinstance(b, ExcelError):
                return b
            return _datedif(a, b, args[2])  # type: ignore[arg-type]
        if name == "DAYS360":
            if len(args) not in (2, 3):
                return VALUE
            a, b = _serial_to_date(args[0]), _serial_to_date(args[1])
            if isinstance(a, ExcelError):
                return a
            if isinstance(b, ExcelError):
                return b
            european = False
            if len(args) == 3:
                if isinstance(args[2], bool):
                    european = args[2]
                elif _is_num(args[2]):
                    european = float(args[2]) != 0.0  # type: ignore[arg-type]
                else:
                    return VALUE
            return _days360(a, b, european)  # type: ignore[arg-type]
        if name == "YEARFRAC":
            if len(args) not in (2, 3):
                return VALUE
            a, b = _serial_to_date(args[0]), _serial_to_date(args[1])
            if isinstance(a, ExcelError):
                return a
            if isinstance(b, ExcelError):
                return b
            basis = 0
            if len(args) == 3:
                if not _is_num(args[2]):
                    return VALUE
                basis = int(args[2])  # type: ignore[arg-type]
            if basis < 0 or basis > 4:
                return NUM
            return _yearfrac(a, b, basis)  # type: ignore[arg-type]
        if name in ("COUPNUM", "COUPDAYS", "COUPDAYBS", "COUPDAYSNC",
                    "COUPNCD", "COUPPCD"):
            if len(args) not in (3, 4):
                return VALUE
            settle, maturity = _serial_to_date(args[0]), _serial_to_date(args[1])
            if isinstance(settle, ExcelError):
                return settle
            if isinstance(maturity, ExcelError):
                return maturity
            if not _is_num(args[2]):
                return VALUE
            freq = int(args[2])  # type: ignore[arg-type]
            basis = 0
            if len(args) == 4:
                if not _is_num(args[3]):
                    return VALUE
                basis = int(args[3])  # type: ignore[arg-type]
            return _coup(settle, maturity, freq, basis, name)  # type: ignore[arg-type]
        if name == "TIME":
            # TIME(hour, minute, second) — each argument truncates to
            # an integer and overflow rolls forward (TIME(0,90,0) is
            # 01:30); the result is the fraction of the day, wrapped
            # at 24h. A negative total is #NUM!, as in Excel.
            if len(args) != 3 or not all(_is_num(a) for a in args):
                return VALUE
            h, m, s = (int(a) for a in args)  # type: ignore[arg-type]
            total = h * 3600 + m * 60 + s
            if total < 0:
                return NUM
            return (total % 86400) / 86400.0
        if name in ("HOUR", "MINUTE", "SECOND"):
            if len(args) != 1:
                return VALUE
            secs = _time_seconds(args[0])
            if isinstance(secs, ExcelError):
                return secs
            if name == "HOUR":
                return float(secs // 3600)  # type: ignore[operator]
            if name == "MINUTE":
                return float((secs % 3600) // 60)  # type: ignore[operator]
            return float(secs % 60)  # type: ignore[operator]
        if name in ("NETWORKDAYS", "WORKDAY"):
            # Working-day calendar math over the serial epoch. The
            # optional holidays argument is a range (or single date)
            # of serials; holidays on weekends change nothing, as in
            # Excel. WORKDAY's zero-day case returns the start serial
            # unchanged.
            if name == "NETWORKDAYS" and len(args) not in (2, 3):
                return VALUE
            if name == "WORKDAY" and (
                    len(args) not in (2, 3) or not _is_num(args[1])):
                return VALUE
            start = _serial_to_date(args[0])
            if isinstance(start, ExcelError):
                return start
            holidays: set[int] = set()
            if len(args) == 3:
                hs = _holiday_serials(_flatten([args[2]]))
                if hs is None:
                    return VALUE
                holidays = hs
            if name == "NETWORKDAYS":
                end = _serial_to_date(args[1])
                if isinstance(end, ExcelError):
                    return end
                return _networkdays(start, end, holidays)  # type: ignore[arg-type]
            out = _workday(start, int(args[1]), holidays)  # type: ignore[arg-type]
            serial = _date_to_serial(out)
            return serial if serial >= 0 else NUM
        if name in ("NETWORKDAYS.INTL", "WORKDAY.INTL"):
            # .INTL variants: an explicit weekend argument (code number
            # or 7-char Mon..Sun string) sits between the dates/days
            # and the optional holidays. Omitted weekend = Sat/Sun.
            is_net = name.startswith("NETWORKDAYS")
            if len(args) not in (2, 3, 4):
                return VALUE
            if not is_net and not _is_num(args[1]):
                return VALUE
            start = _serial_to_date(args[0])
            if isinstance(start, ExcelError):
                return start
            weekend = _DEFAULT_WEEKEND
            hol_idx = 2
            if len(args) >= 3:
                ws = _weekend_set(args[2])
                if ws is None:
                    return VALUE
                weekend = ws
                hol_idx = 3
            holidays = set()
            if len(args) > hol_idx:
                hs = _holiday_serials(_flatten([args[hol_idx]]))
                if hs is None:
                    return VALUE
                holidays = hs
            if is_net:
                end = _serial_to_date(args[1])
                if isinstance(end, ExcelError):
                    return end
                return _networkdays(start, end, holidays, weekend)  # type: ignore[arg-type]
            out = _workday(start, int(args[1]), holidays, weekend)  # type: ignore[arg-type]
            serial = _date_to_serial(out)
            return serial if serial >= 0 else NUM
        if name == "VALUE":
            if len(args) != 1:
                return VALUE
            return _value_from_text(args[0])
        if name == "DATEVALUE":
            if len(args) != 1:
                return VALUE
            return _datevalue_from_text(args[0])
        if name == "TIMEVALUE":
            if len(args) != 1:
                return VALUE
            return _timevalue_from_text(args[0])
        if name == "TEXT":
            if len(args) != 2:
                return VALUE
            return _text_format(args[0], args[1])
        if name == "TEXTJOIN":
            if len(args) < 3:
                return VALUE
            delim = _to_text(args[0])
            if isinstance(delim, ExcelError):
                return delim
            ignore = args[1] if isinstance(args[1], bool) else (
                float(args[1]) != 0.0 if _is_num(args[1]) else None)
            if ignore is None:
                return VALUE
            parts = [_to_text(v) for v in _flatten(args[2:])]
            if any(isinstance(p, ExcelError) for p in parts):
                return VALUE
            texts = [str(p) for p in parts]
            if ignore:
                texts = [t for t in texts if t != ""]
            return str(delim).join(texts)
        if name == "ROUND":
            if len(args) != 2 or not _is_num(args[0]) or not _is_num(args[1]):
                return VALUE
            places = int(args[1])  # type: ignore[arg-type]
            factor = 10.0 ** places
            return math.floor(abs(float(args[0])) * factor + 0.5) / factor * (1 if float(args[0]) >= 0 else -1)  # type: ignore[arg-type]
        if name in ("ROUNDUP", "ROUNDDOWN"):
            if len(args) != 2 or not _is_num(args[0]) or not _is_num(args[1]):
                return VALUE
            places = int(args[1])  # type: ignore[arg-type]
            factor = 10.0 ** places
            scaled = abs(float(args[0])) * factor  # type: ignore[arg-type]
            done = math.ceil(scaled) if name == "ROUNDUP" else math.floor(scaled)
            return done / factor * (1 if float(args[0]) >= 0 else -1)  # type: ignore[arg-type]
        if name == "INT":
            return float(math.floor(float(args[0]))) if len(args) == 1 and _is_num(args[0]) else VALUE  # type: ignore[arg-type]
        if name == "MOD":
            if len(args) == 2 and _is_num(args[0]) and _is_num(args[1]):
                if float(args[1]) == 0:  # type: ignore[arg-type]
                    return DIV0
                return float(args[0]) % float(args[1])  # type: ignore[operator]
            return VALUE
        if name == "ABS":
            return abs(float(args[0])) if len(args) == 1 and _is_num(args[0]) else VALUE
        if name == "SQRT":
            if len(args) == 1 and _is_num(args[0]):
                return math.sqrt(float(args[0])) if float(args[0]) >= 0 else VALUE  # type: ignore[arg-type]
            return VALUE
        if name == "POWER":
            if len(args) == 2 and _is_num(args[0]) and _is_num(args[1]):
                try:
                    return math.pow(float(args[0]), float(args[1]))  # type: ignore[arg-type]
                except (OverflowError, ValueError):
                    return VALUE
            return VALUE
        if name in ("CONCAT", "CONCATENATE"):
            parts = [_to_text(v) for v in flat]
            if any(isinstance(p, ExcelError) for p in parts):
                return VALUE
            return "".join(str(p) for p in parts)
        if name == "LEN":
            t = _to_text(args[0]) if len(args) == 1 else VALUE
            return VALUE if isinstance(t, ExcelError) else float(len(str(t)))
        if name in ("UPPER", "LOWER"):
            t = _to_text(args[0]) if len(args) == 1 else VALUE
            if isinstance(t, ExcelError):
                return t
            return str(t).upper() if name == "UPPER" else str(t).lower()
        if name in ("LEFT", "RIGHT"):
            if len(args) not in (1, 2):
                return VALUE
            t = _to_text(args[0])
            if isinstance(t, ExcelError):
                return t
            n = int(args[1]) if len(args) == 2 and _is_num(args[1]) else 1
            if n < 0:
                return VALUE
            s = str(t)
            return s[:n] if name == "LEFT" else (s[-n:] if n else "")
        if name == "MID":
            if len(args) != 3 or not _is_num(args[1]) or not _is_num(args[2]):
                return VALUE
            t = _to_text(args[0])
            if isinstance(t, ExcelError):
                return t
            start, count = int(args[1]), int(args[2])  # type: ignore[arg-type]
            if start < 1 or count < 0:
                return VALUE
            return str(t)[start - 1:start - 1 + count]
        if name in ("TEXTBEFORE", "TEXTAFTER"):
            # TEXTBEFORE/AFTER(text, delimiter, [instance_num],
            # [match_mode], [match_end], [if_not_found]) — Excel 365
            # text extraction. instance_num counts from the start, or
            # from the end when negative; match_mode 1 is a
            # case-insensitive search; match_end 1 treats the end of
            # the text as a delimiter instead of an error; a miss with
            # neither is #N/A (or if_not_found when supplied).
            if len(args) < 2 or len(args) > 6:
                return VALUE
            t, d = _to_text(args[0]), _to_text(args[1])
            if isinstance(t, ExcelError):
                return t
            if isinstance(d, ExcelError):
                return d
            t, d = str(t), str(d)
            inst, match_mode, match_end = 1, 0, 0
            for slot, raw in enumerate(args[2:5]):
                if not _is_num(raw):
                    return VALUE
                if slot == 0:
                    inst = int(raw)  # type: ignore[arg-type]
                elif slot == 1:
                    match_mode = int(raw)  # type: ignore[arg-type]
                else:
                    match_end = int(raw)  # type: ignore[arg-type]
            if inst == 0:
                return VALUE
            before = name == "TEXTBEFORE"
            if d == "":
                return ("" if inst > 0 else t) if before else (t if inst > 0 else "")
            hay = t.casefold() if match_mode == 1 else t
            needle = d.casefold() if match_mode == 1 else d
            occ: list[int] = []
            pos = 0
            while True:
                i = hay.find(needle, pos)
                if i < 0:
                    break
                occ.append(i)
                pos = i + max(1, len(needle))
            idx: int | None = None
            if 0 < inst <= len(occ):
                idx = occ[inst - 1]
            elif inst < 0 and len(occ) + inst >= 0:
                idx = occ[len(occ) + inst]
            if idx is None:
                if match_end == 1:
                    return t if before else ""
                return args[5] if len(args) == 6 else NA
            return t[:idx] if before else t[idx + len(d):]
        if name == "SUBSTITUTE":
            # SUBSTITUTE(text, old, new, [instance_num]) — case-sensitive;
            # an empty old text changes nothing (Excel returns the text).
            if len(args) not in (3, 4):
                return VALUE
            t, old, new = _to_text(args[0]), _to_text(args[1]), _to_text(args[2])
            for v in (t, old, new):
                if isinstance(v, ExcelError):
                    return v
            t, old, new = str(t), str(old), str(new)
            if old == "":
                return t
            if len(args) == 4:
                if not _is_num(args[3]):
                    return VALUE
                inst = int(args[3])  # type: ignore[arg-type]
                if inst < 1:
                    return VALUE
                pos, count, idx = 0, 0, -1
                while True:
                    i = t.find(old, pos)
                    if i < 0:
                        break
                    count += 1
                    if count == inst:
                        idx = i
                        break
                    pos = i + len(old)
                return t if idx < 0 else t[:idx] + new + t[idx + len(old):]
            return t.replace(old, new)
        if name == "REPLACE":
            # REPLACE(old_text, start_num, num_chars, new_text) —
            # 1-based; a start past the end appends.
            if len(args) != 4 or not _is_num(args[1]) or not _is_num(args[2]):
                return VALUE
            t, new = _to_text(args[0]), _to_text(args[3])
            if isinstance(t, ExcelError):
                return t
            if isinstance(new, ExcelError):
                return new
            start, count = int(args[1]), int(args[2])  # type: ignore[arg-type]
            if start < 1 or count < 0:
                return VALUE
            t = str(t)
            return t[:start - 1] + str(new) + t[start - 1 + count:]
        if name in ("FIND", "SEARCH"):
            # FIND/SEARCH(find_text, within_text, [start_num]) — the
            # 1-based position of the first match at or after start_num,
            # #VALUE! when there is none. FIND is case-sensitive with no
            # wildcards; SEARCH is case-insensitive and treats ? as any
            # single character and * as any run (a literal ?, * or ~ is
            # escaped with a leading ~).
            if len(args) not in (2, 3):
                return VALUE
            needle, hay = _to_text(args[0]), _to_text(args[1])
            if isinstance(needle, ExcelError):
                return needle
            if isinstance(hay, ExcelError):
                return hay
            needle, hay = str(needle), str(hay)
            start = 1
            if len(args) == 3:
                if not _is_num(args[2]):
                    return VALUE
                start = int(args[2])  # type: ignore[arg-type]
            if start < 1 or start > len(hay) + 1:
                return VALUE
            if needle == "":
                return float(start)
            if name == "FIND":
                i = hay.find(needle, start - 1)
                return float(i + 1) if i >= 0 else VALUE
            pat: list[str] = []
            j = 0
            while j < len(needle):
                c = needle[j]
                if c == "~" and j + 1 < len(needle) and needle[j + 1] in "?*~":
                    pat.append(re.escape(needle[j + 1]))
                    j += 2
                elif c == "?":
                    pat.append(".")
                    j += 1
                elif c == "*":
                    pat.append(".*")
                    j += 1
                else:
                    pat.append(re.escape(c))
                    j += 1
            m = re.search("".join(pat), hay[start - 1:],
                          re.IGNORECASE | re.DOTALL)
            return float(start + m.start()) if m else VALUE
        if name == "EXACT":
            # EXACT(text1, text2) — case-sensitive equality; numbers
            # compare by their text form, as Excel compares them.
            if len(args) != 2:
                return VALUE
            a, b = _to_text(args[0]), _to_text(args[1])
            if isinstance(a, ExcelError):
                return a
            if isinstance(b, ExcelError):
                return b
            return str(a) == str(b)
        if name == "REPT":
            # REPT(text, times) — Excel caps the result at 32,767 chars.
            if len(args) != 2 or not _is_num(args[1]):
                return VALUE
            t = _to_text(args[0])
            if isinstance(t, ExcelError):
                return t
            n = int(args[1])  # type: ignore[arg-type]
            if n < 0:
                return VALUE
            out = str(t) * n
            return out if len(out) <= 32767 else VALUE
        if name == "TRIM":
            t = _to_text(args[0]) if len(args) == 1 else VALUE
            if isinstance(t, ExcelError):
                return t
            return " ".join(str(t).split())
        if name == "PROPER":
            t = _to_text(args[0]) if len(args) == 1 else VALUE
            if isinstance(t, ExcelError):
                return t
            return str(t).title()
        if name == "NA":
            return NA
        return NAME
