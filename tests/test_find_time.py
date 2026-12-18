"""outlook_find_time without Outlook: working hours, rooms, optional people."""

from __future__ import annotations

import datetime as dt

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import call

MON = dt.date(2027, 1, 4)  # a Monday, in the future


def at(day: int, h: int, m: int = 0) -> str:
    return dt.datetime.combine(MON + dt.timedelta(days=day), dt.time(h, m)).isoformat(timespec="minutes")


class Calendars:
    def __init__(self, busy):
        self.busy, self.asked = busy, []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def get_free_busy(self, people, start, end, interval):
        self.asked.append((people, start, end, interval))
        out = []
        for who in people:
            if who not in self.busy:
                out.append({"who": who, "error": "no free/busy information"})
            else:
                out.append({"who": who.split("@")[0].title(),
                            "busy": [{"start": s, "end": e, "status": st} for s, e, st in self.busy[who]]})
        return {"people": out}


@pytest.fixture
def cals():
    c = Calendars({
        "ana@x": [(at(0, 9), at(0, 11), "busy"), (at(0, 13), at(0, 14), "tentative")],
        "ben@x": [(at(0, 11), at(0, 12), "out_of_office"), (at(0, 15), at(0, 16), "working_elsewhere")],
        "dan@x": [(at(0, 12), at(0, 13), "busy")],
        "room1@x": [(at(0, 9), at(0, 17), "busy")],
        "room2@x": [(at(0, 9), at(0, 12), "busy")],
    })
    be.use(c, Worker(budget=2, queue_wait=2))
    yield c
    be.worker().stop()


def find(**kw):
    args = {"people": ["ana@x", "ben@x"], "start": at(0, 0), "end": at(0, 23, 59), "duration_minutes": 60}
    args.update(kw)
    return call("outlook_find_time", args)


def starts(out):
    return [s["start"][-5:] for s in out["suggestions"]]


def test_everyone_free_in_working_hours(cals):
    out = find(max_per_day=10)
    # 09-11 Ana busy, 11-12 Ben away, 13-14 Ana tentative; 15-16 Ben elsewhere counts as free
    assert starts(out) == ["12:00", "14:00", "15:00", "16:00"]
    assert starts(find()) == ["12:00", "15:00", "16:00"]          # three a day, spread out
    assert cals.asked[0][3] == 15


def test_suggestions_do_not_overlap_and_respect_the_day(cals):
    out = find(max_per_day=10)
    times = [dt.datetime.fromisoformat(s["start"]) for s in out["suggestions"]]
    assert all(b - a >= dt.timedelta(hours=1) for a, b in zip(times, times[1:]))
    assert all(dt.time(9) <= t.time() and (t + dt.timedelta(hours=1)).time() <= dt.time(17) for t in times)


def test_tentative_can_count_as_free(cals):
    assert "13:00" in starts(find(tentative_is_free=True, max_per_day=10))
    assert "13:00" not in starts(find(max_per_day=10))


def test_optional_people_rank_first(cals):
    out = find(optional=["dan@x"], max_per_day=10)
    first = out["suggestions"][0]
    assert first["optional_busy"] == [] and first["start"][-5:] == "14:00"
    assert {"start": at(0, 12), "end": at(0, 13), "optional_busy": ["Dan"]} in out["suggestions"]


def test_rooms_one_must_be_free(cals):
    out = find(rooms=["room1@x", "room2@x"], max_per_day=10)
    assert all(s["rooms_free"] == ["Room2"] for s in out["suggestions"])
    with pytest.raises(OutlookError, match="cannot see any of the rooms"):
        find(rooms=["nowhere@x"])


def test_unknown_people_are_reported(cals):
    out = find(people=["ana@x", "ghost@x"])
    assert out["unknown"] == [{"who": "ghost@x", "error": "no free/busy information"}]
    assert out["suggestions"]


def test_days_and_limits(cals):
    out = call("outlook_find_time", {"people": ["dan@x"], "start": at(0, 0), "end": at(6, 23),
                                      "duration_minutes": 30, "days": ["sun", "mon"], "max_per_day": 2,
                                      "limit": 3})
    days = [dt.date.fromisoformat(s["start"][:10]).weekday() for s in out["suggestions"]]
    assert set(days) <= {0, 6} and days.count(0) <= 2 and len(days) == 3


def test_no_fit_and_bad_arguments(cals):
    out = find(people=["room1@x"])
    assert out["suggestions"] == [] and "No time fits" in out["note"]
    for kw, words in (({"end": at(0, 0)}, "before `end`"), ({"end": at(40, 0)}, "a month"),
                      ({"day_start": "18:00"}, "day_start"), ({"duration_minutes": 600}, "longer than")):
        with pytest.raises(OutlookError, match=words):
            find(**kw)
    with pytest.raises(OutlookError, match="already over"):
        find(start="2020-01-01T09:00", end="2020-01-02T09:00")
