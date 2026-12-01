"""Self-check for card_collection_plan's date rules (cycle 15 as shipped in trunk)."""
import datetime as dt

import card_collection_plan as ccp

D = dt.date


def test_dates():
    # Cycle 15: events 20261102 / 20261201 were in events.xlsx, events 3-4 not yet.
    r = ccp.dates(D(2026, 11, 19), 8, [D(2026, 11, 19), D(2026, 12, 3)])
    assert r["cycle_end"] == "2027-01-13 23:59:59"
    assert r["refresh_by_day"] == {1000: "2026/12/03 07:00:00", 1001: "2026/12/17 07:00:00",
                                   1002: "2026/12/31 07:00:00"}
    g = r["recommend_gift"]
    assert g[18303] == ("2026-11-28 00:00:00", "2026-11-29 23:59:59")
    assert g[18321] == ("2027-01-02 00:00:00", "2027-01-03 23:59:59")
    assert g[18323] == ("2027-01-12 00:00:00", "2027-01-13 23:59:59")
    assert len(r["warnings"]) == 2                                  # events 3, 4 assumed


def test_weekend_and_guards():
    assert ccp.nth_weekend(D(2027, 1, 16), 1) == D(2027, 1, 16)     # event starting on a Saturday
    assert ccp.nth_weekend(D(2027, 1, 17), 1) == D(2027, 1, 23)     # ...on a Sunday: next Saturday
    # A 7-day first event has no 2nd weekend inside it: flagged, not silently shifted.
    r = ccp.dates(D(2027, 1, 14), 8, [], [D(2027, 1, 14), D(2027, 1, 21), D(2027, 2, 4), D(2027, 2, 18)])
    assert any("18303" in w for w in r["warnings"]), r["warnings"]
    try:
        ccp.dates(D(2027, 1, 14), 8, [], [D(2027, 1, 14), D(2027, 3, 20), D(2027, 2, 4), D(2027, 2, 18)])
        raise AssertionError("expected bad event starts to fail")
    except ValueError:
        pass


if __name__ == "__main__":
    test_dates()
    test_weekend_and_guards()
    print("ok")
