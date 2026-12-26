"""When a series takes place, checked against the days Outlook for Mac itself
gives for the same series (measured 2026-12-25)."""

import datetime as dt
import re
import zoneinfo

import pytest

from ms_outlook_mcp.recurrence import Unclear, occurrences

D = dt.datetime


def text(start, end, rule, *more, zone="Here", known=None, inside=()):
    """Calendar text as Outlook writes it: folded lines, quoted time zones."""
    z = f';TZID="{zone}"' if zone else ""
    zones = ["BEGIN:VTIMEZONE", f"TZID:{zone}", *([f"X-ENTOURAGE-CFTIMEZONE:{known}"] if known else []), "BEGIN:STANDARD",
             "RRULE:FREQ=YEARLY;INTERVAL=1;BYDAY=1SU;BYMO", " NTH=11", "DTSTART:20071104T020000", "END:STANDARD", "END:VTIMEZONE"] if zone else []
    lines = ["BEGIN:VCALENDAR", *zones, "BEGIN:VEVENT", "UID:x", f"DTSTART{z}:{start}", f"DTEND{z}:{end}", "SUMMARY:Lunch: DTSTART",
             *([f"RRULE:{rule}"] if rule else []), *inside, "END:VEVENT", *more, "END:VCALENDAR", ""]
    return "\r\n".join(lines)


def days(start, rule, since, until, **kw):
    end = (D.strptime(start, "%Y%m%dT%H%M%S") + dt.timedelta(hours=1)).strftime("%Y%m%dT%H%M%S")
    got = occurrences(text(start, end, rule, zone=None, **kw), D.fromisoformat(since), D.fromisoformat(until))
    assert all(e - s == dt.timedelta(hours=1) for s, e in got)
    return [s.strftime("%m-%d") for s, _ in got]


@pytest.mark.parametrize("start, rule, since, until, want", [
    ("20260131T100000", "FREQ=MONTHLY;INTERVAL=1;BYMONTHDAY=31;WKST=SU", "2026-02-01", "2026-07-01", "02-28 03-31 04-30 05-31 06-30"),
    ("20260130T100000", "FREQ=MONTHLY;INTERVAL=1;BYMONTHDAY=-1", "2026-02-01", "2026-04-01", "02-28 03-31"),
    ("20240229T100000", "FREQ=YEARLY;INTERVAL=1;BYMONTHDAY=29;BYMONTH=2;WKST=SU", "2026-01-01", "2026-12-31", "02-28"),
    ("20240229T100000", "FREQ=YEARLY;INTERVAL=1;BYMONTHDAY=29;BYMONTH=2;WKST=SU", "2028-01-01", "2028-12-31", "02-29"),
    ("20260130T100000", "FREQ=MONTHLY;INTERVAL=1;BYDAY=-1MO,-1TU,-1WE,-1TH,-1FR;WKST=SU", "2026-02-01", "2026-06-01", "02-27 03-31 04-30 05-29"),
    ("20260130T100000", "FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1", "2026-02-01", "2026-06-01", "02-27 03-31 04-30 05-29"),
    ("20260101T100000", "FREQ=MONTHLY;BYDAY=SU,MO,TU,WE,TH,FR,SA;BYSETPOS=1", "2026-01-15", "2026-03-15", "02-01 03-01"),
    ("20260113T100000", "FREQ=MONTHLY;INTERVAL=2;BYDAY=2TU;WKST=SU", "2026-02-01", "2026-06-01", "03-10 05-12"),
    ("20260130T100000", "FREQ=MONTHLY;BYDAY=5FR", "2026-02-01", "2026-05-01", "02-27 03-27 04-24"),
    ("20261028T100000", "FREQ=WEEKLY;INTERVAL=2;BYDAY=SU,WE;WKST=SU", "2026-10-01", "2026-12-10", "10-28 11-08 11-11 11-22 11-25 12-06 12-09"),
    ("20261028T100000", "FREQ=WEEKLY;INTERVAL=2;BYDAY=SU,WE;WKST=MO", "2026-10-01", "2026-11-20", "10-28 11-01 11-11 11-15"),
    ("20261201T100000", "FREQ=DAILY;COUNT=5;INTERVAL=3;WKST=SU", "2026-11-01", "2027-02-01", "12-01 12-04 12-07 12-10 12-13"),
    ("20261201T100000", "FREQ=DAILY;COUNT=5;INTERVAL=3;WKST=SU", "2026-12-08", "2026-12-12", "12-10"),
    ("20261201T090000", "FREQ=WEEKLY;UNTIL=20261222T235959;INTERVAL=1;BYDAY=TU;WKST=SU", "2026-11-01", "2027-02-01", "12-01 12-08 12-15 12-22"),
    ("20261201T090000", "FREQ=WEEKLY;UNTIL=20261222;BYDAY=TU", "2026-12-20", "2027-02-01", "12-22"),
    ("20251120T100000", "FREQ=YEARLY;INTERVAL=1;BYDAY=3TH;BYMONTH=11;WKST=SU", "2026-01-01", "2026-12-31", "11-19"),
    ("20260120T100000", "FREQ=YEARLY;BYDAY=3TH;BYMONTH=1", "2026-01-01", "2027-12-31", "01-21"),  # this year's was before the start
    ("20250310T100000", "FREQ=YEARLY;INTERVAL=2;BYMONTHDAY=10;BYMONTH=3", "2026-01-01", "2030-12-31", "03-10 03-10"),
    ("20261202T100000", "FREQ=WEEKLY;COUNT=3;BYDAY=TU", "2026-12-01", "2027-02-01", "12-08 12-15 12-22"),  # its first time is not one of them
    ("20261202T100000", "FREQ=WEEKLY", "2026-12-08", "2026-12-20", "12-09 12-16"),
])
def test_the_days_outlook_gives(start, rule, since, until, want):
    assert days(start, rule, since, until) == want.split()


def test_only_what_overlaps_the_times_asked_for():
    t = text("20261201T100000", "20261201T110000", "FREQ=DAILY", zone=None)
    ask = lambda a, b: [s.strftime("%d %H") for s, _ in occurrences(t, D.fromisoformat(a), D.fromisoformat(b))]  # noqa: E731
    assert ask("2026-12-05T10:30", "2026-12-05T10:45") == ["05 10"] and ask("2026-12-05T11:00", "2026-12-06T10:00") == []
    assert ask("2026-12-05T10:59", "2026-12-06T10:01") == ["05 10", "06 10"] and ask("2026-11-01T00:00", "2026-12-01T10:00") == []


def test_a_series_longer_than_a_day_and_one_over_midnight():
    t = text("20261206T000000", "20261208T000000", "FREQ=WEEKLY;COUNT=3;BYDAY=SU", zone=None)
    assert occurrences(t, D(2026, 12, 7), D(2026, 12, 14)) == [(D(2026, 12, 6), D(2026, 12, 8)), (D(2026, 12, 13), D(2026, 12, 15))]
    t = text("20261201T230000", "20261202T010000", "FREQ=DAILY", zone=None)
    assert occurrences(t, D(2026, 12, 5, 0, 30), D(2026, 12, 5, 9)) == [(D(2026, 12, 4, 23), D(2026, 12, 5, 1))]


def test_deleted_moved_and_changed_ones_are_left_out():
    moved = ["BEGIN:VEVENT", "RECURRENCE-ID:20261208T090000", "DTSTART:20261209T150000", "DTEND:20261209T160000", "END:VEVENT"]
    alarm = ["BEGIN:VALARM", "DTSTART:20200101T000000", "END:VALARM"]
    t = text("20261201T090000", "20261201T093000", "FREQ=WEEKLY;COUNT=6;BYDAY=TU,TH", *moved, zone=None,
             inside=["EXDATE:20261203T090000,20261215T090000", *alarm])
    assert [s.day for s, _ in occurrences(t, D(2026, 12, 1), D(2027, 1, 30))] == [1, 10, 17]  # they count among the six


@pytest.fixture
def here(monkeypatch):
    """This computer in Israel, wherever it is."""
    import time
    pytest.importorskip("zoneinfo")
    from zoneinfo import ZoneInfo
    if not hasattr(time, "tzset"):
        pytest.skip("Windows has no tzset")
    try:
        ZoneInfo("US/Eastern")
    except Exception:  # noqa: BLE001
        pytest.skip("no time zones on this computer")
    monkeypatch.setenv("TZ", "Asia/Jerusalem")
    time.tzset()
    yield
    monkeypatch.undo()
    time.tzset()


def test_a_series_in_another_time_zone_follows_its_clock(here):
    t = text("20260302T090000", "20260302T100000", "FREQ=WEEKLY;BYDAY=MO", zone="Eastern Standard Time", known="US/Eastern",
             inside=['EXDATE;TZID="Eastern Standard Time":20260316T090000', "EXDATE:20260323T130000Z"])
    got = dict((s.strftime("%m-%d"), (s.hour, e.hour)) for s, e in occurrences(t, D(2026, 3, 1), D(2026, 11, 10)))
    assert [got.get(d) for d in ("03-02", "03-09", "03-16", "03-23", "03-30", "10-26", "11-02")] == [(16, 17), (15, 16), None, None, (16, 17), (15, 16), (16, 17)]


def test_a_day_that_is_another_day_here(here):
    t = text("20261201T200000", "20261201T210000", "FREQ=WEEKLY;UNTIL=20261209T010000Z;BYDAY=TU", zone="Eastern Standard Time", known="US/Eastern")
    assert occurrences(t, D(2026, 12, 9), D(2026, 12, 31)) == [(D(2026, 12, 9, 3), D(2026, 12, 9, 4))]
    assert occurrences(t, D(2026, 12, 8), D(2026, 12, 9, 3)) == []
    ny = lambda rule, *inside: [s.day for s, _ in occurrences(text("20261201T200000", "20261201T210000", rule, zone="Eastern Standard Time",  # noqa: E731
                                                                   known="US/Eastern", inside=inside), D(2026, 12, 1), D(2026, 12, 25))]
    assert ny("FREQ=WEEKLY;UNTIL=20261208T010000Z;BYDAY=TU") == [2]  # which is the 7th there
    assert ny("FREQ=WEEKLY;BYDAY=TU", "EXDATE:20261209T010000Z") == [2, 16, 23]
    t = text("20261202T030000", "20261202T040000", "FREQ=DAILY", zone="Tokyo Standard Time", known="Asia/Tokyo")  # a day ahead of here
    assert occurrences(t, D(2026, 12, 9, 12), D(2026, 12, 9, 21)) == [(D(2026, 12, 9, 20), D(2026, 12, 9, 21))]


@pytest.mark.parametrize("rule", ["FREQ=HOURLY", "", "FREQ=DAILY;INTERVAL=0", "FREQ=DAILY;INTERVAL=x", "FREQ=DAILY;BYHOUR=9", "FREQ=WEEKLY;BYDAY=1MO",
                                  "FREQ=WEEKLY;BYDAY=XX", "FREQ=WEEKLY;WKST=XX", "FREQ=MONTHLY;BYDAY=MO", "FREQ=MONTHLY;BYDAY=1MO,2TU", "FREQ=MONTHLY;BYDAY=-2MO",
                                  "FREQ=MONTHLY;BYMONTHDAY=1,15", "FREQ=MONTHLY;BYMONTHDAY=-2", "FREQ=MONTHLY;BYMONTHDAY=32", "FREQ=YEARLY;BYDAY=20MO",
                                  "FREQ=YEARLY;BYDAY=2MO", "FREQ=MONTHLY;BYMONTHDAY=15;BYSETPOS=-1", "FREQ=YEARLY;BYSETPOS=1", "FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=5", "FREQ=MONTHLY;BYDAY=FR;BYSETPOS=1;BYMONTHDAY=13", "FREQ=YEARLY;BYMONTH=13", "FREQ=DAILY;UNTIL=soon", "FREQ=DAILY;COUNT=x"])
def test_a_rule_it_does_not_know_is_an_error_not_a_guess(rule):
    with pytest.raises(Unclear):
        occurrences(text("20261201T100000", "20261201T110000", rule, zone=None), D(2026, 12, 1), D(2027, 12, 31))


def test_text_that_is_not_one_series_is_an_error():
    ask = lambda t: occurrences(t, D(2026, 12, 1), D(2026, 12, 31))  # noqa: E731
    one = ["BEGIN:VEVENT", "DTSTART:20261201T100000", "DTEND:20261201T110000", "RRULE:FREQ=DAILY", "END:VEVENT"]
    for wrong in ("", "nothing", "\n".join(one * 2), "\n".join(one[:2] + one[3:]), "\n".join([*one[:-1], "RDATE:20261224T100000", one[-1]]),
                  text("20261301T100000", "20261201T110000", "FREQ=DAILY", zone=None)):
        with pytest.raises(Unclear):
            ask(wrong)
    with pytest.raises(Unclear, match="'Mars Time'"):
        ask(text("20261201T100000", "20261201T110000", "FREQ=DAILY", zone="Mars Time"))
    assert len(ask("\r".join(one))) == 30


def test_a_text_that_starts_at_another_time_than_the_event_is_not_trusted(here):
    t = text("20260302T090000", "20260302T100000", "FREQ=WEEKLY;BYDAY=MO", zone="Eastern Standard Time", known="US/Eastern")
    assert occurrences(t, D(2026, 3, 1), D(2026, 3, 3), D(2026, 3, 2, 16)) == [(D(2026, 3, 2, 16), D(2026, 3, 2, 17))]
    with pytest.raises(Unclear, match="start at 2026-03-02 16:00"):
        occurrences(t, D(2026, 3, 1), D(2026, 3, 3), D(2026, 3, 2, 9))


def test_the_end_of_the_calendar_is_no_error():
    for rule in ("FREQ=DAILY", "FREQ=WEEKLY", "FREQ=MONTHLY", "FREQ=YEARLY"):
        assert occurrences(text("20261201T100000", "20261201T110000", rule, zone=None), D(9999, 12, 1), D(9999, 12, 31)) is not None


def test_how_many_occurrences_were_changed():
    from ms_outlook_mcp.recurrence import changed
    plain = "BEGIN:VEVENT\nDTSTART:20261201T090000\nDTEND:20261201T093000\nRRULE:FREQ=DAILY\nEND:VEVENT\n"
    assert changed(plain) == 0
    with pytest.raises(Unclear):
        changed("")
    gone = plain.replace("END:VEVENT", "EXDATE;TZID=\"Israel Standard Time\":20261202T090000\nEXDATE:20261203T090000,20261204T090000\nEND:VEVENT")
    assert changed(gone) == 3 and changed(gone + "BEGIN:VEVENT\nRECURRENCE-ID:20261205T090000\nDTSTART:20261205T150000\nEND:VEVENT\n") == 4


def test_an_occurrence_only_looked_at_is_not_a_changed_one(monkeypatch):
    """Outlook writes it all the same, with its planned time (tried 2026-12-26)."""
    from ms_outlook_mcp.recurrence import changed
    alarm = "BEGIN:VALARM\nACTION:DISPLAY\nTRIGGER:-PT15M\nEND:VALARM\n"
    whole = ("BEGIN:VEVENT\nUID:a\nLAST-MODIFIED:1\nDTSTART;TZID=\"Here\":20261201T090000\nDTEND;TZID=\"Here\":20261201T093000\nSUMMARY:Stand-up\n"
             "RRULE:FREQ=DAILY\nX-MICROSOFT-CDO-BUSYSTATUS:BUSY\nX-MICROSOFT-CDO-INSTTYPE:1\n" + alarm + "END:VEVENT\n")
    seen = ("BEGIN:VEVENT\nUID:a\nLAST-MODIFIED:2\nRECURRENCE-ID;TZID=\"Here\":20261202T090000\nDTSTART;TZID=\"Here\":20261202T090000\n"
            "DTEND;TZID=\"Here\":20261202T093000\nSUMMARY:Stand-up\nX-MICROSOFT-CDO-INSTTYPE:3\n" + alarm + "END:VEVENT\n")
    assert changed(whole + seen) == changed(seen + whole) == 0
    for was, now in (("DTSTART;TZID=\"Here\":20261202T09", "DTSTART;TZID=\"Here\":20261202T08"), ("T093000\nSUMMARY", "T100000\nSUMMARY"), ("Stand-up", "Lunch"),
                     ("SUMMARY:", "LOCATION:Blue\nSUMMARY:"), ("SUMMARY:Stand-up\n", ""), ("SUMMARY:", "X-MICROSOFT-CDO-BUSYSTATUS:FREE\nSUMMARY:"), ("-PT15M", "-PT5M"),
                     (alarm, ""), ("DTEND;TZID=\"Here\":20261202T093000\n", "")):
        assert was in seen and changed(whole + seen.replace(was, now)) == 1, was
    assert changed(whole + seen.replace("SUMMARY:", "X-MICROSOFT-CDO-BUSYSTATUS:BUSY\nSUMMARY:")) == 0
    assert changed(whole + seen.replace("SUMMARY:", "X-MICROSOFT-CDO-APPT-SEQUENCE:1\nX-MICROSOFT-CDO-OWNERAPPTID:7\nSUMMARY:")) == 0
    gone = 'EXDATE;TZID="Here":20261203T090000\nRRULE:FREQ=DAILY\n'  # counted once, whoever has the line
    assert changed(whole.replace("RRULE:FREQ=DAILY\n", gone) + seen.replace("SUMMARY:", gone + "SUMMARY:")) == 1
    zones = "BEGIN:VTIMEZONE\nTZID:Here\nX-ENTOURAGE-CFTIMEZONE:Pretend\nEND:VTIMEZONE\n"
    monkeypatch.setattr(zoneinfo, "ZoneInfo", lambda name: {"Pretend": dt.timezone(dt.timedelta(hours=2))}[name])  # Windows has no list of its own
    utc = seen.replace('RECURRENCE-ID;TZID="Here":20261202T090000', "RECURRENCE-ID:20261202T070000Z")
    assert changed(zones + whole + utc) == 0 and changed(zones + whole + utc.replace("070000Z", "080000Z")) == 1
    assert changed(whole + utc) == 1  # in a zone that isn't known: may be
    later = seen.replace('DTSTART;TZID="Here":20261202T09', 'DTSTART;TZID="Here":20261202T11').replace("T093000\nSUMMARY", "T113000\nSUMMARY")
    assert changed(whole + later) == 1 and changed(re.sub("DTEND.*\n", "", whole + seen)) == 1  # as long, but moved; how long isn't said
