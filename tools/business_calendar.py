#!/usr/bin/env python3
"""Business-day count on the EUR TARGET calendar, with a table of extra closing days (#721).

The Python reference of the day count of the workbook (Params: DaycountConvention,
YearConvention, Calendar). It holds three things:

- the TARGET closing days of a year, by rule, so that no yearly list has to be extended:
  1 January, Good Friday, Easter Monday, 1 May, 25 December and 26 December, with Good Friday
  and Easter Monday from the Gregorian Easter. Saturday and Sunday are not business days;
- the count of business days between two dates: the first date is excluded, the last is
  included, and an interval that runs backwards counts negative;
- the day count that turns a pair of dates into years: the ACTUAL days between them, counted
  on the workbook's calendar, over the days of the conventional year (366, 365, 364, 360, 252
  or 250, or ACTUAL: each calendar year over its own counted days, ACT/ACT ISDA, #885). ``NONE`` counts every day; ``TABLE`` every day except those of the table, so
  calendar days while the table is empty; ``TARGET`` and ``TARGET+TABLE`` the business days of
  the TARGET rule, without or with the table's days; ``WEEKENDS`` and ``WEEKENDS+TABLE`` the
  weekdays, without or with the table's days (#884). ``NONE``, ``TARGET`` and ``WEEKENDS``
  ignore the table.

A :class:`Calendar` is either the TARGET rule, optionally with extra closing days, or a table
of closing days alone. Weekends are never counted twice, so a table may list a holiday that
falls on one. :meth:`Calendar.fingerprint` identifies the calendar for the evidence of a run.

Range of validity of the TARGET rule: the system opened on 1 January 1999. In 1999 its closing
days were 1 January, 25 December and 31 December. Good Friday, Easter Monday, 1 May and
26 December closed it from 2000, and 31 December once more in 2001. Dates before 1 January 1999
are refused. There is no upper limit: the Gregorian Easter rule is exact for every year of the
Gregorian calendar.
"""

from __future__ import annotations

import datetime as dt
import hashlib
from collections.abc import Iterable
from dataclasses import dataclass

# The days of the conventional year that YearConvention allows.
YEAR_BASES = (366.0, 365.0, 364.0, 360.0, 252.0, 250.0)
# YearConvention ACTUAL, the ACT/ACT ISDA convention (#885): each calendar year over its own days, counted on
# the calendar (year_fraction).
YEAR_ACTUAL = "ACTUAL"
CALENDAR_TARGET = "TARGET"
CALENDAR_BOTH = "TARGET+TABLE"
CALENDAR_TABLE = "TABLE"
# No closing day, and the weekend alone, with or without the table (#884).
CALENDAR_NONE = "NONE"
CALENDAR_WEEKENDS = "WEEKENDS"
CALENDAR_WEEKENDS_TABLE = "WEEKENDS+TABLE"
CALENDARS = (CALENDAR_NONE, CALENDAR_TABLE, CALENDAR_TARGET, CALENDAR_BOTH, CALENDAR_WEEKENDS,
             CALENDAR_WEEKENDS_TABLE)
# The calendars that read the table of closing days; the others ignore it, whatever it holds.
CALENDARS_WITH_TABLE = frozenset({CALENDAR_TABLE, CALENDAR_BOTH, CALENDAR_WEEKENDS_TABLE})

# The first year of the TARGET calendar.
FIRST_YEAR = 1999
# From this year the system also closes on Good Friday, Easter Monday, 1 May and 26 December.
FULL_RULE_YEAR = 2000
# The years in which it also closed on 31 December.
NEW_YEAR_EVE_YEARS = frozenset({1998, 1999, 2001})


class CalendarError(ValueError):
    """A date outside the range of validity of a calendar, or an unknown convention."""


def easter_sunday(year: int) -> dt.date:
    """The date of Easter Sunday in the Gregorian calendar (the Anonymous Gregorian algorithm)."""
    a = year % 19
    b, c = divmod(year, 100)
    d, e = divmod(b, 4)
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = divmod(c, 4)
    el = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * el) // 451
    month, day = divmod(h + el - 7 * m + 114, 31)
    return dt.date(year, month, day + 1)


def target_holidays(year: int) -> frozenset[dt.date]:
    """The days on which TARGET is closed in a year, weekends included when they are holidays."""
    if year < FIRST_YEAR:
        raise CalendarError(f"TARGET opened in {FIRST_YEAR}: year {year} is outside its range")
    days = {dt.date(year, 1, 1), dt.date(year, 12, 25)}
    if year >= FULL_RULE_YEAR:
        easter = easter_sunday(year)
        days |= {easter - dt.timedelta(days=2), easter + dt.timedelta(days=1),
                 dt.date(year, 5, 1), dt.date(year, 12, 26)}
    if year in NEW_YEAR_EVE_YEARS:
        days.add(dt.date(year, 12, 31))
    return frozenset(days)


# The weekend mask (#892), as K-PRICING's KPR_Cal_IsWeekend and SACCR_WeekendMask: a bit per day, Monday 1,
# Tuesday 2, Wednesday 4, Thursday 8, Friday 16, Saturday 32, Sunday 64. 96 is Saturday and Sunday.
WEEKEND_DEFAULT = 96
WEEKEND_ALL_DAYS = 127
WEEKEND_DAYS = {"MON": 1, "MONDAY": 1, "TUE": 2, "TUES": 2, "TUESDAY": 2, "WED": 4, "WEDNESDAY": 4,
                "THU": 8, "THUR": 8, "THURS": 8, "THURSDAY": 8, "FRI": 16, "FRIDAY": 16,
                "SAT": 32, "SATURDAY": 32, "SUN": 64, "SUNDAY": 64}


def weekend_mask(value: object = None) -> int:
    """The weekend mask a value gives, as SACCR_WeekendMask reads it (#892).

    None, a blank text and 0 are the default, 96; a whole number from 1 to 126, or a text that is one, is the
    mask; day names (SAT, SUNDAY, ...) separated by spaces or + , ; / \\ - _ . add their bits. Raises
    CalendarError for 127 (no business day would be left), a text of seven 0s and 1s (Excel's
    NETWORKDAYS.INTL form, which would read as another number), a fraction, a number out of range, a boolean
    or an unknown name.
    """
    if value is None:
        return WEEKEND_DEFAULT
    if isinstance(value, bool):
        raise CalendarError(f"a weekend mask is not a boolean: {value!r}")
    text = str(value).strip().upper()
    if isinstance(value, str) and len(text) == 7 and set(text) <= {"0", "1"}:
        raise CalendarError(f"{value!r} is Excel's NETWORKDAYS.INTL form: use the 7-bit mask (96 = Sat+Sun)")
    if not text:
        return WEEKEND_DEFAULT
    try:
        number = float(text)
    except ValueError:
        number = None
    if number is not None:
        if number != int(number) or not 0 <= number < WEEKEND_ALL_DAYS:
            raise CalendarError(f"a weekend mask is a whole number from 0 to 126: {value!r}")
        return int(number) or WEEKEND_DEFAULT
    for separator in "+,;/\\-_.\t":
        text = text.replace(separator, " ")
    mask = 0
    for name in text.split():
        if name not in WEEKEND_DAYS:
            raise CalendarError(f"unknown day name {name!r} in the weekend mask {value!r}")
        mask |= WEEKEND_DAYS[name]
    if mask == WEEKEND_ALL_DAYS:
        raise CalendarError("a weekend of every day leaves no business day")
    return mask or WEEKEND_DEFAULT


def is_weekend(day: dt.date, weekend: int = WEEKEND_DEFAULT) -> bool:
    """Whether ``day`` is a day of the weekend mask (#892)."""
    return bool(weekend >> day.weekday() & 1)


def weekdays_through(day: dt.date, weekend: int = WEEKEND_DEFAULT) -> int:
    """The number of open days, those not in the weekend mask, from 1 January of year 1 up to and including
    ``day`` (#892); with the default, the Mondays to Fridays."""
    index = day.toordinal() - 1  # ordinal 1 is a Monday
    open_days = [weekday for weekday in range(7) if not weekend >> weekday & 1]
    return len(open_days) * (index // 7) + sum(1 for weekday in open_days if weekday <= index % 7)


@dataclass(frozen=True)
class Calendar:
    """The closing days of a calendar: the TARGET rule and/or a table of extra days."""

    use_target: bool
    table: frozenset[dt.date]
    weekend: int = WEEKEND_DEFAULT

    @staticmethod
    def target(extra: Iterable[dt.date] = (), weekend: int = WEEKEND_DEFAULT) -> Calendar:
        """The TARGET rule, with extra closing days if any, on a weekend mask (#892)."""
        return Calendar(True, frozenset(extra), weekend)

    @staticmethod
    def from_table(days: Iterable[dt.date], weekend: int = WEEKEND_DEFAULT) -> Calendar:
        """A calendar made of the weekend and of the days of the table only."""
        return Calendar(False, frozenset(days), weekend)

    def holidays_in(self, year: int) -> frozenset[dt.date]:
        """The closing days of a year, from the rule and from the table."""
        rule = target_holidays(year) if self.use_target else frozenset()
        return rule | {day for day in self.table if day.year == year}

    def is_business_day(self, day: dt.date) -> bool:
        # The holidays come first, so that a date outside the range is refused on a weekend too.
        holidays = self.holidays_in(day.year)
        return not is_weekend(day, self.weekend) and day not in holidays

    def business_days(self, start: dt.date, end: dt.date) -> int:
        """Business days in (start, end]; negative when ``end`` is before ``start``."""
        if end < start:
            return -self.business_days(end, start)
        count = weekdays_through(end, self.weekend) - weekdays_through(start, self.weekend)
        for year in range(start.year, end.year + 1):
            count -= sum(1 for day in self.holidays_in(year)
                         if not is_weekend(day, self.weekend) and start < day <= end)
        return count

    def fingerprint(self) -> str:
        """Eight hexadecimal characters that identify the rule and the table."""
        text = ("TARGET" if self.use_target else "TABLE") + ";" \
            + ";".join(day.isoformat() for day in sorted(self.table)) \
            + ("" if self.weekend == WEEKEND_DEFAULT else f";weekend={self.weekend}")
        return hashlib.sha256(text.encode("ascii")).hexdigest()[:8].upper()


def counted_days(start: dt.date, end: dt.date, calendar: str = CALENDAR_TABLE,
                 table: Iterable[dt.date] = (), weekend: int = WEEKEND_DEFAULT) -> int:
    """The ACTUAL days in (start, end] that the workbook's calendar counts; negative when reversed.

    ``TARGET``, ``TARGET+TABLE``, ``WEEKENDS`` and ``WEEKENDS+TABLE`` count business days (the
    weekend and the closing days are not counted). ``TABLE`` counts every day except those of the
    table, each once, weekends included. ``NONE`` counts every day. A calendar that does not read
    the table (``CALENDARS_WITH_TABLE``) ignores it. ``weekend`` is the weekend mask of the business-day
    calendars (#892); ``TABLE`` and ``NONE`` ignore it.
    """
    if calendar not in CALENDARS:
        raise CalendarError(f"unknown calendar {calendar!r}: use one of {CALENDARS}")
    if end < start:
        return -counted_days(end, start, calendar, table, weekend)
    if calendar not in CALENDARS_WITH_TABLE:
        table = ()
    if calendar in (CALENDAR_TARGET, CALENDAR_BOTH):
        return Calendar.target(table, weekend).business_days(start, end)
    if calendar in (CALENDAR_WEEKENDS, CALENDAR_WEEKENDS_TABLE):
        return Calendar.from_table(table, weekend).business_days(start, end)
    return (end - start).days - sum(1 for day in set(table) if start < day <= end)


def year_days_counted(year: int, calendar: str = CALENDAR_TABLE, table: Iterable[dt.date] = (),
                      weekend: int = WEEKEND_DEFAULT) -> int:
    """The days the calendar counts in the whole calendar ``year``, the denominator of ACTUAL (#885): those of
    (1 January, 1 January of the next year], split as ``year_fraction`` splits an interval."""
    days = counted_days(dt.date(year, 1, 1), dt.date(year + 1, 1, 1), calendar, table, weekend)
    if days <= 0:
        raise CalendarError(f"the calendar counts no day in {year}")
    return days


def year_fraction(start: dt.date, end: dt.date, calendar: str = CALENDAR_TABLE,
                  table: Iterable[dt.date] = (), weekend: int = WEEKEND_DEFAULT) -> float:
    """The time from ``start`` to ``end`` in years with YearConvention ACTUAL (#885): the days counted in each
    calendar year over the days counted in that whole year, summed; a year wholly inside the interval is 1.

    The years are split on 1 January, as ACT/ACT ISDA does: ISDA counts the first day and not the last,
    ``counted_days`` the last and not the first, so (day, 1 January] holds as many days as [day, 1 January).
    With NONE, or TABLE and an empty table, this is ACT/ACT ISDA exactly. Negative when ``end`` is before
    ``start``.
    """
    if end < start:
        return -year_fraction(end, start, calendar, table, weekend)
    table = tuple(table)

    def counted(a: dt.date, b: dt.date) -> int:
        return counted_days(a, b, calendar, table, weekend)

    def whole(year: int) -> int:
        return year_days_counted(year, calendar, table, weekend)

    if start.year == end.year:
        return counted(start, end) / whole(start.year)
    next_year, last_year = dt.date(start.year + 1, 1, 1), dt.date(end.year, 1, 1)
    return (counted(start, next_year) / whole(start.year) + (end.year - start.year - 1)
            + counted(last_year, end) / whole(end.year))


def years_between(start: dt.date, end: dt.date, year_days: float | str = 365.0,
                  calendar: str = CALENDAR_TABLE, table: Iterable[dt.date] = (),
                  weekend: int = WEEKEND_DEFAULT) -> float:
    """The time from ``start`` to ``end`` in years: the counted days over the days of the year, or with
    ``YEAR_ACTUAL`` each calendar year over its own counted days (``year_fraction``)."""
    if year_days == YEAR_ACTUAL:
        return year_fraction(start, end, calendar, table, weekend)
    if year_days not in YEAR_BASES:
        raise CalendarError(f"unknown day-count convention {year_days!r}: use one of {YEAR_BASES} or {YEAR_ACTUAL}")
    return counted_days(start, end, calendar, table, weekend) / float(year_days)
