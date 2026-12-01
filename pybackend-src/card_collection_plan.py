"""Album card collection: the next cycle's IDs and dates (dry run, writes nothing).

IDs (cycle, card packs, shop token item) go through branch_ids so parallel branches don't clash.
Dates: cycle start/end, the 4 card-collection event starts (events.xlsx where those events already
exist, else 14-day spacing), refresh_by_day 集卡活动V2刷新时间 (events 2-4 at 07:00) and the
recommend_gift windows (PDF rule, checked against cycle 15).

Usage: card_collection_plan.py <design_dir> [--weeks 8] [--event-starts 2027-01-14,...] [--after 14]
--after replays from an older cycle (dates only) so the rule can be checked against what shipped.
"""
import datetime as dt
import json
import os
import sys

import openpyxl

import branch_ids
import card_collection_rename as ccr

DAY = dt.timedelta(days=1)
REFRESH_IDS = (1000, 1001, 1002)        # refresh_by_day rows = start of events 2, 3, 4
# recommend_gift row -> (event index 0-3, n-th weekend from the event start) or "last2" (cycle's last 2 days)
GIFTS = {18306: (0, 1), 18303: (0, 2), 18304: (1, 2), 18305: (2, 2),
         18321: (3, 1), 18322: (3, 2), 18323: "last2"}


def _rows(design, xlsx, sheet):
    wb = openpyxl.load_workbook(os.path.join(design, xlsx), read_only=True, data_only=True)
    try:
        rows = list(wb[sheet].iter_rows(values_only=True))
    finally:
        wb.close()
    return [str(h or "").split("\n")[0].strip() for h in rows[0]], rows[1:]


def _date(v):
    return dt.datetime.strptime(str(v).strip()[:10].replace("/", "-"), "%Y-%m-%d").date()


def cycle_start_end(design, cycle_id):
    h, rows = _rows(design, "card_collection.xlsx", "card_collection")
    for r in rows:
        if branch_ids.to_int(r[0]) == cycle_id:
            return _date(r[h.index("开始时间")]), _date(r[h.index("结束时间")])
    raise ValueError(f"cycle {cycle_id} not found")


def event_starts(design, start, end):
    """Starts of card-collection events (最终奖励自选卡包 set) inside [start, end], sorted."""
    h, rows = _rows(design, "events.xlsx", "events")
    cs, ck = h.index("开始时间"), h.index("最终奖励自选卡包")
    out = []
    for r in rows:
        if r[ck] and r[cs] and not str(r[0]).startswith("//"):
            d = _date(r[cs])
            if start <= d <= end:
                out.append(d)
    return sorted(set(out))


def nth_weekend(event_start, n):
    """Saturday of the n-th weekend on/after the event start."""
    first = event_start + dt.timedelta(days=(5 - event_start.weekday()) % 7)
    return first + (n - 1) * 7 * DAY


def dates(start, weeks, known_starts, override=None):
    end = start + (weeks * 7 - 1) * DAY
    warnings = []
    if override:
        starts = override
    else:
        starts = [d for d in known_starts if start <= d <= end]
        if not starts or starts[0] != start:
            starts = [start] + starts
        while len(starts) < 4:
            starts.append(starts[-1] + 14 * DAY)
            warnings.append(f"event {len(starts)} start {starts[-1]} assumed (+14 days): not in events.xlsx yet")
    if len(starts) != 4 or starts != sorted(starts) or starts[-1] > end:
        raise ValueError(f"need 4 ascending event starts inside the cycle, got {starts}")

    gifts = {}
    for gid, rule in GIFTS.items():
        if rule == "last2":
            s, e = end - DAY, end
        else:
            i, n = rule
            s = nth_weekend(starts[i], n)
            e = s + DAY
            limit = starts[i + 1] - DAY if i < 3 else end
            if e > limit:
                warnings.append(f"recommend_gift {gid}: weekend {s} runs past its event (ends {limit})")
        gifts[gid] = (f"{s} 00:00:00", f"{e} 23:59:59")
    return {
        "cycle_start": f"{start} 00:00:05", "cycle_end": f"{end} 23:59:59", "weeks": weeks,
        "event_starts": [str(d) for d in starts],
        "refresh_by_day": {rid: f"{d:%Y/%m/%d} 07:00:00" for rid, d in zip(REFRESH_IDS, starts[1:])},
        "recommend_gift": gifts, "warnings": warnings,
    }


def next_ids(design):
    h, rows = _rows(design, "card_collection.xlsx", "card_collection")
    cycle = max(branch_ids.to_int(r[0]) or 0 for r in rows) + 1
    cycle = branch_ids.bump(cycle, "card_collection.xlsx", "card_collection", 1, header=h[0], what="card cycle")
    packs, token, _ = ccr.latest_cycle(design)
    aliases = ccr.item_aliases(design)
    new_packs = ccr.propose_ids(design, packs, aliases.keys())
    band = [i for i in aliases if 1000 <= i < 1100]      # virtual-item band the shop tokens live in
    tok = max(band) + 1
    tok = branch_ids.bump(tok, "item.xlsx", "item", 1, header="物品ID", lo=1000, hi=1100, what="shop token")
    while tok in aliases:
        tok += 1
    if tok >= 1100:
        raise ValueError("item band 1000-1099 is full: pick the shop token id by hand")
    return {"cycle_id": cycle, "pack_ids": dict(zip(map(str, packs), new_packs)),
            "token_item": {"old": token, "new": tok}}


def plan(design, weeks=None, override=None, after=None):
    branch_ids.set_active(design)
    h, rows = _rows(design, "card_collection.xlsx", "card_collection")
    last_id = after or max(branch_ids.to_int(r[0]) or 0 for r in rows)
    p_start, p_end = cycle_start_end(design, last_id)
    start = p_end + DAY
    weeks = weeks or ((p_end - p_start).days + 1) // 7       # default: same length as the previous cycle
    end = start + (weeks * 7 - 1) * DAY
    out = dates(start, weeks, event_starts(design, start, end), override)
    out["after_cycle"] = last_id
    if after is None:
        out.update(next_ids(design))
    return out


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    args = sys.argv[1:]
    if not args:
        print("Error: Missing design folder path")
        sys.exit(1)
    o = dict(zip(args[1::2], args[2::2]))
    try:
        override = [_date(x) for x in o["--event-starts"].split(",")] if "--event-starts" in o else None
        r = plan(args[0], int(o["--weeks"]) if "--weeks" in o else None, override,
                 int(o["--after"]) if "--after" in o else None)
        print(json.dumps(r, ensure_ascii=False, default=str))
    except Exception as e:
        print(f"Python Error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
