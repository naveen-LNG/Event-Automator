"""Parses the real Feishu roadmap export and joins it against real config
workbooks. Skips cleanly if either isn't present on this machine."""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import sprint_board as sb

import datetime as dt

# Runs from pybackend-src/ and from pybackend_dist/python/: find the repo's roadmap folder.
_here = os.path.dirname(os.path.abspath(__file__))
ROADMAP_DIR = next((p for p in (os.path.join(_here, *[".."] * n, "ideationData", "Roadmap") for n in (1, 2))
                    if os.path.isdir(p)), "")
ROADMAP = os.path.join(ROADMAP_DIR, "Roadmap_2026.xlsx")
ROADMAP_2027 = os.path.join(ROADMAP_DIR, "Roadmap_2027.xlsx")
SKIPBO_ROOT = os.environ.get("EA_SKIPBO_ROOT", r"D:\Work\SkipBo")
DESIGN = os.path.join(SKIPBO_ROOT, r"branches\Misc\design\DesignData\WorkSpcae_Design\design")

def check(c, m):
    if not c:
        print("FAIL:", m); sys.exit(1)

# The roadmaps are committed, so a missing one is a failure, not a skip:
# a stale hardcoded path here skipped this whole suite unnoticed for months.
check(os.path.exists(ROADMAP), f"roadmap export missing: {ROADMAP}")
check(os.path.exists(ROADMAP_2027), f"roadmap export missing: {ROADMAP_2027}")

# ---- 2027 export: Quarter row added, LiveOps block moved to row 6 ----
# Parsed with the wrong year on purpose: the year must come from the file.
s27 = sb.read_roadmap(ROADMAP_2027, 2026)
check(len(s27) == 26, f"2027: expected 26 sprint columns, got {len(s27)}")
check(all(s["roadmap_year"] == 2027 for s in s27), "2027: roadmap_year not taken from the filename")
check(all(s["start"] and s["end"] for s in s27),
      f"2027: undated sprints {[s['name'] for s in s27 if not s['start']]}")
# Launch Date is a real date in this export: it must equal the parsed start.
for s in s27:
    launch = dt.date(1899, 12, 30) + dt.timedelta(days=int(s["launch_hint"]))
    check(launch.isoformat() == s["start"], f"2027 {s['name']}: start {s['start']} != launch {launch}")
print("OK  2027: 26 sprints, every start equals its Launch Date")
# Year rollover: the file opens on a Dec->Jan sprint and ends in late December.
check((s27[0]["start"], s27[0]["end"]) == ("2026-12-31", "2027-01-13"), f"2027 Jan Event 1: {s27[0]}")
check((s27[1]["start"], s27[-1]["end"]) == ("2027-01-14", "2027-12-29"), "2027: rollover drifted")
check(all(a["end"] < b["start"] for a, b in zip(s27, s27[1:])), "2027: sprints overlap or are out of order")
print("OK  2027 rollover: Jan Event 1 = 2026-12-31..2027-01-13, Dec Event 2 ends 2027-12-29")
# No LiveOps line dropped: every non-empty line is a section header, event or update.
g27 = sb._read_grid(ROADMAP_2027)
live_row = sb._row_map(g27)["liveops"]
check(live_row == 6, f"2027: LiveOps row should be 6, got {live_row}")
for s in s27:
    lines = [l for l in g27[(live_row, s["column"])].split("\n") if l.strip()]
    headers = sum(1 for l in lines if l.strip().lower().startswith(("event:", "main regular updates", "update:")))
    check(len(lines) == headers + len(s["events"]) + len(s["updates"]),
          f"2027 {s['name']}: {len(lines)} lines vs {headers}+{len(s['events'])}+{len(s['updates'])}")
check(sb._planned_chapters(s27[-1]) == [117], f"2027 Dec Event 2 chapter: {sb._planned_chapters(s27[-1])}")
print("OK  2027: no LiveOps line dropped; Dec Event 2 plans chapter 117")

# ---- Both years merged, as the app loads them ----
allsp = sb.read_roadmaps(ROADMAP_DIR, 2027)
names = [s["name"] for s in allsp]
check(len(names) == len(set(names)), "merged: duplicate sprint names")
jan1 = [s for s in allsp if s["start"] == "2026-12-31"]
check(len(jan1) == 1 and jan1[0]["name"] == "Jan Event 1 (2027)", f"merged: 12-31 sprint not taken from 2027: {jan1}")
check(jan1[0]["events"][0]["title"] == "Management", "merged: 2027 plan should win for 12-31 (2026 file says Sort)")
dated = [s["start"] for s in allsp if s["start"]]
check(dated == sorted(dated), "merged: not in date order")
check(len(allsp) == 22 - 2 + 26, f"merged: expected 46 columns, got {len(allsp)}")
# With today's year = 2027, the 2026 file must still parse as 2026.
check(next(s for s in allsp if s["name"] == "May Event 1 (2026)")["start"] == "2026-04-30",
      "merged: 2026 file re-dated by year_hint")
today = dt.date(2026, 12, 8)
check(sb._pick_sprint(allsp, "Dec Event 1", today)["start"] == "2026-12-03", "bare name should pick nearest year")
check(sb._pick_sprint(allsp, "May Event 1", dt.date(2027, 5, 1))["name"] == "★ May Event 1 (2027)",
      "bare name should ignore the star and pick 2027")
print(f"OK  merged: {len(allsp)} columns, 2027 wins on 12-31, names unique, bare names resolve")

sprints = sb.read_roadmap(ROADMAP, 2027)
check([s["start"] for s in sprints if s["name"] == "Jan Event 2"] == ["2027-01-14"],
      "2026 file: Jan Event 2 should roll into 2027")
check(len(sprints) >= 20, f"expected ~22 sprint columns, got {len(sprints)}")
print(f"OK  parsed {len(sprints)} columns from Strict-OOXML roadmap (openpyxl cannot read this file at all)")

by = {s["name"]: s for s in sprints}

# Store Submission columns are milestones, not sprints.
ms = [s for s in sprints if s["is_milestone"]]
check(len(ms) == 3, f"expected 3 Store Submission milestones, got {len(ms)}")
print(f"OK  {len(ms)} Store Submission milestones flagged, not offered as sprints")

# Window comes from the primary event, not the longer overlay campaign.
aug1 = by["Aug Event 1"]
check(aug1["start"] == "2026-08-06" and aug1["end"] == "2026-08-19",
      f"Aug Event 1 window wrong: {aug1['start']}..{aug1['end']}")
check([o["title"] for o in aug1["overlays"]] == ["Alice Themed Event"],
      f"overlay not separated: {aug1['overlays']}")
print("OK  window = primary event (08-06..08-19); 'Alice Themed Event' kept as an overlay")

# The double-dash typo in the source sheet must still map to a tab.
aug2 = by["Aug Event 2"]
streak = [u for u in aug2["updates"] if u["tab"] == "streak_challenge"]
check(streak, "'- - Streak Challenge refresh' (source typo) failed to map")
print("OK  source typo '- - Streak Challenge refresh' still maps to the Streak tab")

# The design side is an SVN working copy that only the design machines have.
if not os.path.isdir(DESIGN):
    print(f"SKIP: design working copy not present at {DESIGN}; roadmap-only checks passed"); sys.exit(0)

# Date join: roadmap marketing name -> internal config code.
st = sb.sprint_status(DESIGN, aug1)
ev = sb._match_event_config(DESIGN, aug1)
check(ev and ev["alias"].startswith("Dessert2608"), f"date join failed: {ev}")
check(ev["exact"], "Aug Event 1 should match its config window exactly")
print(f"OK  date join: 'Five-Star Picnic' -> {ev['alias']} (exact)")

counts = {t["tab"]: t["count"] for t in st["tabs"]}
check(counts["minigames"] == 5, f"expected 5 minigames in the window, got {counts['minigames']}")
check(counts["full_screen_gift"] <= 2,
      f"full_screen_gift not filtered to 栏位归属=16 (got {counts['full_screen_gift']})")
print(f"OK  per-tab counts sane (minigames=5, full-screen gift={counts['full_screen_gift']} after slot-16 filter)")
# Both read recommend_gift by header: an inserted Alias column once made full-screen read 0 forever.
check(counts["full_screen_gift"] >= 1, "full_screen_gift found no 栏位归属=16 row in Aug Event 1")
check(counts["event_packs"] >= 8, f"Aug Event 1 stage packs (A-D slot rows) not found: {counts['event_packs']}")
check(all("event pack" not in o.lower() for o in st["other_updates"]),
      f"'Event Pack theme refresh' still listed as unactionable: {st['other_updates']}")
print(f"OK  Event Packs tab claims its roadmap line and finds {counts['event_packs']} slot rows")

# Long cycles count only in the sprint they START in, and Decoration Shop is read
# from 皮肤Item 预计下架时间. Nov Event 2 (11-19) planned all four; Nov Event 1 none.
nov = {s["name"]: s for s in sprints}
st_n2 = {t["tab"]: t for t in sb.sprint_status(DESIGN, nov["Nov Event 2"])["tabs"]}
st_n1 = {t["tab"]: t for t in sb.sprint_status(DESIGN, nov["Nov Event 1"])["tabs"]}
for tab in ("holiday_bp", "battlepass", "card_collection", "decoration_shop"):
    check(st_n2[tab]["status"] == "done", f"Nov Event 2 {tab}: {st_n2[tab]['status']}")
for tab in ("battlepass", "card_collection", "decoration_shop"):
    check(st_n1[tab]["status"] == "n/a", f"Nov Event 1 {tab} should be n/a (cycle started earlier): {st_n1[tab]['status']}")
check(st_n2["decoration_shop"]["count"] == 3, f"deco renew = 3 items, got {st_n2['decoration_shop']['count']}")
check(st_n1["holiday_bp"]["count"] == 1, f"retired holiday BPs (end pushed to 11-30) leak in: {st_n1['holiday_bp']['count']}")
print("OK  Nov Event 2: Holiday BP, Battle Pass, Card Collection, Decoration Shop configured; none leak into Nov Event 1")

# Drift the board must surface: a planned sprint with no configured event comes
# back unmatched and with its tabs outstanding.
#
# The sprint is searched for, not named. This was pinned to Sep Event 1 and
# broke the day somebody configured Sep Event 1 - which is precisely the work
# the board exists to prompt, so the test was penalising its own success. A
# roadmap always has unconfigured sprints ahead of today.
unconfigured = [s for s in sprints
                if not s.get("is_milestone")
                and sb._match_event_config(DESIGN, s) is None]
if unconfigured:
    sp_u = unconfigured[0]
    todo = [t["label"] for t in sb.sprint_status(DESIGN, sp_u)["tabs"]
            if t["status"] == "todo"]
    check(len(todo) >= 6,
          f"expected many TODOs for unconfigured {sp_u['name']}, got {todo}")
    print(f"OK  drift found: '{sp_u['name']}' planned but not configured "
          f"({len(todo)} tabs outstanding)")
else:
    print("SKIP  every sprint in the roadmap is configured, so the "
          "unconfigured-drift path was not exercised this run")

# Some sprint must still JOIN to a configured event, or the date-join logic has
# stopped working entirely. Searched, not named, for the same reason as above -
# I pinned this one to Sep Event 2 while fixing the previous pinning, and it
# broke one run later when that sprint's config moved.
joined = [(s["name"], m) for s in sprints
          if (m := sb._match_event_config(DESIGN, s)) is not None]
check(joined, "no sprint in the roadmap joins to a configured event at all")
print(f"OK  {len(joined)} sprint(s) join to a config, e.g. "
      f"{joined[0][0]} -> {joined[0][1]['alias']}")

# A configured event whose dates DISAGREE with the roadmap must come back
# inexact, so the board can say so.
#
# The sprint is searched for rather than named. This was pinned to Sep Event 2
# and its 09-28 vs 09-30 disagreement, so the assertion was really claiming that
# production design data still contains a specific mistake - and it failed the
# day someone corrected those dates, which is the opposite of what a test should
# reward. Searching keeps the real subject (an inexact match is reported as
# inexact) and survives the data being fixed or new drift turning up elsewhere.
inexact = [(s["name"], m) for s in sprints
           if (m := sb._match_event_config(DESIGN, s)) and not m["exact"]]
if inexact:
    nm, m = inexact[0]
    check(m.get("start") and m.get("end"),
          f"{nm} is flagged inexact but carries no dates to compare: {m}")
    print(f"OK  drift found: {nm} planned ->{by[nm]['end']} but "
          f"{m['alias']} configured ->{m['end']}")
else:
    # Every configured event agreeing with the roadmap is the desired state, so
    # this is not a failure - but it is announced, because a check that quietly
    # stops covering anything is worse than one that fails.
    print("SKIP  no configured event currently disagrees with the roadmap, so "
          "the inexact-match path was not exercised this run")

# Chapter Update is matched by identity, not by date window: the roadmap names
# the chapter ("Chapter 82 + Star Chest") and the check is simply whether that
# number exists in pve_chapter.xlsx. Both directions are pinned here because a
# regex that claimed too much (any line saying "chapter") or too little (only
# one exact phrasing) silently breaks planned-vs-done for every sprint.
check(sb._planned_chapters(aug1) == [82],
      f"Aug Event 1 should plan chapter 82, got {sb._planned_chapters(aug1)}")
ch_aug = [t for t in st["tabs"] if t["tab"] == "chapter"][0]
check(ch_aug["status"] == "done",
      f"chapter 82 exists in pve_chapter.xlsx, expected done, got {ch_aug['status']}")
check(all("hapter" not in o for o in st["other_updates"]),
      f"chapter line still listed as unactionable: {st['other_updates']}")
# The other direction: a sprint whose roadmap line names a chapter must have
# its chapter tab marked planned. Any such sprint will do - naming one is what
# broke three assertions in this file already. (Aug Event 1 above stays pinned
# on purpose: it is a past sprint in a committed roadmap export, and chapter 82
# cannot stop existing, so neither side of it can move under the test.)
planners = [s for s in sprints if sb._planned_chapters(s)]
check(planners, "no sprint in the roadmap plans a chapter at all")
sp_c = planners[-1]
ch_other = [t for t in sb.sprint_status(DESIGN, sp_c)["tabs"]
            if t["tab"] == "chapter"][0]
check(ch_other["planned"],
      f"{sp_c['name']} names chapter {sb._planned_chapters(sp_c)} but its "
      f"chapter tab is not marked planned")
print(f"OK  chapter tab: Aug=ch82 {ch_aug['status']}, "
      f"{sp_c['name']}=ch{sb._planned_chapters(sp_c)} {ch_other['status']}, "
      f"no longer unactionable")

# A line mentioning chapters without naming one must NOT be claimed, or it
# becomes a permanent TODO the tab can never satisfy.
_e, _u = sb._parse_liveops("update:" + chr(10) + "- Chapter art theme refresh", 2026)
check(_u[0]["tab"] is None, f"a numberless chapter line was wrongly claimed: {_u[0]}")
print("OK  numberless 'Chapter art theme refresh' stays unclaimed")

print("\nALL SPRINT BOARD TESTS PASSED")
